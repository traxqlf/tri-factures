"""Base SQLite des factures avec double verrou anti-doublon.

Deux contraintes d'unicite protegent la base :

1. `sha256` : empreinte du fichier PDF (meme fichier renvoye deux fois) ;
2. `(fournisseur_normalise, numero_facture, type)` : meme document re-imprime
   ou renomme par le fournisseur. Le type distingue facture et avoir : un avoir
   peut porter le numero de sa facture d'origine sans etre un doublon.

Toute insertion en violation de l'une de ces contraintes leve
`DoublonDetecte` : le pipeline deplace alors le fichier dans
`doublons_ignores/` sans jamais toucher aux classeurs Excel.
"""

from __future__ import annotations

import hashlib
import json
import logging
import sqlite3
from contextlib import contextmanager
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterator

from src.config import DB_PATH
from src.extractor import FactureExtraite, LigneTVA
from src.identite import CHAMPS_IDENTITE, champs_identite, nettoyer_champ
from src.normalisation import (
    cle_numero,
    forme_juridique,
    identite_fournisseur,
    meme_entite,
    normaliser_fournisseur,
)

logger = logging.getLogger(__name__)

_SCHEMA = """
CREATE TABLE IF NOT EXISTS factures (
    id                    INTEGER PRIMARY KEY AUTOINCREMENT,
    sha256                TEXT    NOT NULL UNIQUE,
    fournisseur           TEXT    NOT NULL,
    fournisseur_normalise TEXT    NOT NULL,
    fournisseur_brut      TEXT    NOT NULL DEFAULT '',
    numero_facture        TEXT    NOT NULL,
    date_facture          TEXT    NOT NULL,
    type                  TEXT    NOT NULL,
    montant_ht            REAL    NOT NULL,
    montant_tva_total     REAL    NOT NULL,
    montant_ttc           REAL    NOT NULL,
    ventilation_json      TEXT    NOT NULL DEFAULT '[]',
    source                TEXT    NOT NULL,
    fichier_source        TEXT    NOT NULL,
    fichier_archive       TEXT    NOT NULL DEFAULT '',
    facture_origine_id    INTEGER,
    destinataire          TEXT    NOT NULL DEFAULT '',
    siren                 TEXT    NOT NULL DEFAULT '',
    numero_tva            TEXT    NOT NULL DEFAULT '',
    iban                  TEXT    NOT NULL DEFAULT '',
    date_echeance         TEXT    NOT NULL DEFAULT '',
    date_paiement         TEXT    NOT NULL DEFAULT '',
    horodatage            TEXT    NOT NULL DEFAULT (datetime('now')),
    UNIQUE (fournisseur_normalise, numero_facture, type)
);

CREATE INDEX IF NOT EXISTS idx_factures_date ON factures (date_facture);
CREATE INDEX IF NOT EXISTS idx_factures_cle  ON factures (fournisseur_normalise, numero_facture, type);

CREATE TABLE IF NOT EXISTS factures_a_valider (
    id                     INTEGER PRIMARY KEY AUTOINCREMENT,
    sha256                 TEXT    NOT NULL UNIQUE,
    fournisseur            TEXT    NOT NULL,
    fournisseur_normalise  TEXT    NOT NULL,
    fournisseur_brut       TEXT    NOT NULL DEFAULT '',
    numero_facture         TEXT    NOT NULL,
    date_facture           TEXT    NOT NULL,
    date_echeance          TEXT    NOT NULL DEFAULT '',
    type                   TEXT    NOT NULL,
    type_document          TEXT    NOT NULL DEFAULT 'facture',
    est_un_avoir           INTEGER NOT NULL DEFAULT 0,
    montant_ht             REAL    NOT NULL,
    montant_tva_total      REAL    NOT NULL,
    montant_ttc            REAL    NOT NULL,
    ventilation_json       TEXT    NOT NULL DEFAULT '[]',
    source                 TEXT    NOT NULL,
    fichier_source         TEXT    NOT NULL,
    fichier_archive        TEXT    NOT NULL DEFAULT '',
    motifs_json            TEXT    NOT NULL DEFAULT '[]',
    devise                 TEXT    NOT NULL DEFAULT 'EUR',
    autoliquidation        INTEGER NOT NULL DEFAULT 0,
    numero_facture_origine TEXT    NOT NULL DEFAULT '',
    destinataire           TEXT    NOT NULL DEFAULT '',
    siren                  TEXT    NOT NULL DEFAULT '',
    numero_tva             TEXT    NOT NULL DEFAULT '',
    iban                   TEXT    NOT NULL DEFAULT '',
    horodatage             TEXT    NOT NULL DEFAULT (datetime('now'))
);

CREATE INDEX IF NOT EXISTS idx_a_valider_cle
    ON factures_a_valider (fournisseur_normalise, numero_facture, type);
"""


class DoublonDetecte(Exception):
    """Levee quand une facture viole l'un des deux verrous d'unicite."""

    def __init__(self, motif: str) -> None:
        super().__init__(motif)
        self.motif = motif


@dataclass(frozen=True)
class FactureAValider:
    """Facture lue mais gardee hors comptabilite en attente d'un humain."""

    id: int
    fournisseur: str
    fournisseur_normalise: str
    numero_facture: str
    date_facture: str
    type: str
    montant_ht: float
    montant_tva_total: float
    montant_ttc: float
    ventilation: list[dict[str, Any]]
    source: str
    motifs: list[str] = field(default_factory=list)
    fournisseur_brut: str = ""
    type_document: str = "facture"
    est_un_avoir: bool = False
    fichier_source: str = ""
    #: Chemin du PDF dans A_VERIFIER tant que la facture n'est pas decidee.
    fichier_archive: str = ""
    sha256: str = ""
    devise: str = "EUR"
    autoliquidation: bool = False
    numero_facture_origine: str = ""
    destinataire: str = ""
    siren: str = ""
    numero_tva: str = ""
    iban: str = ""
    date_echeance: str = ""
    horodatage: str = ""

    @property
    def est_avoir(self) -> bool:
        return bool(self.est_un_avoir or self.type == "AVOIR" or self.type_document == "avoir")

    def vers_facture(self) -> FactureExtraite:
        """Reconstruit la facture extraite pour la controler ou la valider."""
        avoir = self.est_avoir
        return FactureExtraite(
            type_document="avoir" if avoir else "facture",
            fournisseur_brut=self.fournisseur_brut or self.fournisseur,
            numero_facture=self.numero_facture,
            date_facture=self.date_facture,
            date_echeance="" if avoir else self.date_echeance,
            montant_ht=self.montant_ht,
            ventilation_tva=[
                LigneTVA(
                    taux=float(ligne.get("taux", 0.0) or 0.0),
                    base_ht=float(ligne.get("base_ht", 0.0) or 0.0),
                    montant_tva=float(ligne.get("montant_tva", 0.0) or 0.0),
                )
                for ligne in self.ventilation
            ],
            montant_tva_total=self.montant_tva_total,
            montant_ttc=self.montant_ttc,
            est_un_avoir=avoir,
            numero_facture_origine=self.numero_facture_origine,
            devise=self.devise or "EUR",
            autoliquidation=bool(self.autoliquidation),
            destinataire=self.destinataire,
            siren=self.siren,
            numero_tva=self.numero_tva,
            iban=self.iban,
        )


def _facture_a_valider_depuis_ligne(ligne: sqlite3.Row) -> FactureAValider:
    """Traduit une ligne de `factures_a_valider` en objet lisible."""
    try:
        ventilation = json.loads(ligne["ventilation_json"] or "[]")
    except json.JSONDecodeError:
        ventilation = []
    try:
        motifs = json.loads(ligne["motifs_json"] or "[]")
    except json.JSONDecodeError:
        motifs = []
    avoir = ligne["type"] == "AVOIR" or bool(ligne["est_un_avoir"])
    return FactureAValider(
        id=int(ligne["id"]),
        fournisseur=ligne["fournisseur"],
        fournisseur_normalise=ligne["fournisseur_normalise"],
        fournisseur_brut=str(ligne["fournisseur_brut"] or ligne["fournisseur"]),
        numero_facture=ligne["numero_facture"],
        date_facture=ligne["date_facture"],
        date_echeance=str(ligne["date_echeance"] or ""),
        type=ligne["type"],
        type_document=str(ligne["type_document"] or "facture"),
        est_un_avoir=avoir,
        montant_ht=abs(float(ligne["montant_ht"])) if avoir else float(ligne["montant_ht"]),
        montant_tva_total=(
            abs(float(ligne["montant_tva_total"])) if avoir else float(ligne["montant_tva_total"])
        ),
        montant_ttc=abs(float(ligne["montant_ttc"])) if avoir else float(ligne["montant_ttc"]),
        ventilation=ventilation,
        source=ligne["source"],
        motifs=[str(motif) for motif in motifs],
        fichier_source=str(ligne["fichier_source"] or ""),
        fichier_archive=str(ligne["fichier_archive"] or ""),
        sha256=str(ligne["sha256"] or ""),
        devise=str(ligne["devise"] or "EUR"),
        autoliquidation=bool(ligne["autoliquidation"]),
        numero_facture_origine=str(ligne["numero_facture_origine"] or ""),
        destinataire=str(ligne["destinataire"] or ""),
        siren=str(ligne["siren"] or ""),
        numero_tva=str(ligne["numero_tva"] or ""),
        iban=str(ligne["iban"] or ""),
        horodatage=str(ligne["horodatage"] or ""),
    )


@dataclass(frozen=True)
class FactureEnBase:
    """Ligne de la table `factures`."""

    id: int
    fournisseur: str
    fournisseur_normalise: str
    numero_facture: str
    date_facture: str
    type: str
    montant_ht: float
    montant_tva_total: float
    montant_ttc: float
    ventilation: list[dict[str, Any]]
    source: str
    fichier_archive: str
    #: Nom tel qu'il figurait sur la facture (forme juridique comprise).
    fournisseur_brut: str = ""
    #: Pour un avoir, identifiant de la facture d'origine liee.
    facture_origine_id: int | None = None
    #: Empreinte SHA-256 du PDF enregistree a l'arrivee.
    sha256: str = ""
    #: Identite habituelle du fournisseur (memorisee a l'acceptation).
    destinataire: str = ""
    siren: str = ""
    numero_tva: str = ""
    iban: str = ""
    #: Date limite de paiement (AAAA-MM-JJ), vide si absente.
    date_echeance: str = ""
    #: Date de paiement (AAAA-MM-JJ), vide tant que la facture n'est pas payee.
    date_paiement: str = ""


_SQL_INSERT_FACTURE = """
INSERT INTO factures (
    sha256, fournisseur, fournisseur_normalise, fournisseur_brut,
    numero_facture, date_facture, type, montant_ht, montant_tva_total,
    montant_ttc, ventilation_json, source, fichier_source,
    fichier_archive, facture_origine_id,
    destinataire, siren, numero_tva, iban, date_echeance
) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
"""


def _valeurs_facture(
    facture: FactureExtraite,
    empreinte: str,
    source: str,
    fichier_source: str,
    fichier_archive: str,
    facture_origine_id: int | None,
    fournisseur_normalise: str,
) -> tuple[Any, ...]:
    """Valeurs SQL communes a l'enregistrement direct et a la validation."""
    avoir = bool(facture.est_un_avoir or facture.type_document == "avoir")
    origine_id = (
        int(facture_origine_id) if avoir and facture_origine_id is not None else None
    )
    ventilation = [
        {
            "taux": ligne.taux,
            "base_ht": abs(ligne.base_ht) if avoir else ligne.base_ht,
            "montant_tva": abs(ligne.montant_tva) if avoir else ligne.montant_tva,
        }
        for ligne in facture.ventilation_tva
    ]
    identite = champs_identite(facture)
    return (
        empreinte,
        normaliser_fournisseur(facture.fournisseur_brut),
        fournisseur_normalise,
        facture.fournisseur_brut,
        facture.numero_facture,
        facture.date_facture,
        "AVOIR" if avoir else "FACTURE",
        round(abs(facture.montant_ht) if avoir else facture.montant_ht, 2),
        round(
            abs(facture.montant_tva_total) if avoir else facture.montant_tva_total, 2
        ),
        round(abs(facture.montant_ttc) if avoir else facture.montant_ttc, 2),
        json.dumps(ventilation, ensure_ascii=False),
        source,
        fichier_source,
        fichier_archive,
        origine_id,
        identite["destinataire"],
        identite["siren"],
        identite["numero_tva"],
        identite["iban"],
        "" if avoir else str(getattr(facture, "date_echeance", "") or ""),
    )


def _ventilation_positive(ventilation: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Avoir : les lignes de TVA sont stockees en valeur absolue."""
    return [
        {
            **ligne,
            "base_ht": abs(float(ligne.get("base_ht", 0.0) or 0.0)),
            "montant_tva": abs(float(ligne.get("montant_tva", 0.0) or 0.0)),
        }
        for ligne in ventilation
    ]


def _type_facture(valeur: str | None) -> str | None:
    """Type stocke en base : FACTURE ou AVOIR ; None si non precise."""
    texte = str(valeur or "").strip().upper()
    if not texte:
        return None
    return "AVOIR" if texte == "AVOIR" else "FACTURE"


def _type_extrait(facture: Any) -> str:
    """Type d'une facture extraite : FACTURE ou AVOIR."""
    if bool(getattr(facture, "est_un_avoir", False)):
        return "AVOIR"
    type_document = str(getattr(facture, "type_document", "")).strip().lower()
    return "AVOIR" if type_document == "avoir" else "FACTURE"


def _migrer_unicite_par_type(connexion: sqlite3.Connection) -> None:
    """Remplace l'ancienne unicite (fournisseur, numero) par type compris.

    Une facture et un avoir peuvent porter le meme numero chez le meme
    fournisseur : ils ne doivent pas etre pris l'un pour l'autre comme doublon.
    """
    ligne = connexion.execute(
        "SELECT sql FROM sqlite_master WHERE type = 'table' AND name = 'factures'"
    ).fetchone()
    if ligne is None:
        return
    compact = "".join(str(ligne["sql"] or "").lower().split())
    if "unique(fournisseur_normalise,numero_facture,type)" in compact:
        return
    anciennes = {
        str(ligne["name"])
        for ligne in connexion.execute("PRAGMA table_info(factures)")
    }
    connexion.execute("DROP TABLE IF EXISTS factures_nouvelle")
    connexion.execute(
        """
        CREATE TABLE factures_nouvelle (
            id                    INTEGER PRIMARY KEY AUTOINCREMENT,
            sha256                TEXT    NOT NULL UNIQUE,
            fournisseur           TEXT    NOT NULL,
            fournisseur_normalise TEXT    NOT NULL,
            fournisseur_brut      TEXT    NOT NULL DEFAULT '',
            numero_facture        TEXT    NOT NULL,
            date_facture          TEXT    NOT NULL,
            type                  TEXT    NOT NULL,
            montant_ht            REAL    NOT NULL,
            montant_tva_total     REAL    NOT NULL,
            montant_ttc           REAL    NOT NULL,
            ventilation_json      TEXT    NOT NULL DEFAULT '[]',
            source                TEXT    NOT NULL,
            fichier_source        TEXT    NOT NULL,
            fichier_archive       TEXT    NOT NULL DEFAULT '',
            facture_origine_id    INTEGER,
            destinataire          TEXT    NOT NULL DEFAULT '',
            siren                 TEXT    NOT NULL DEFAULT '',
            numero_tva            TEXT    NOT NULL DEFAULT '',
            iban                  TEXT    NOT NULL DEFAULT '',
            date_echeance         TEXT    NOT NULL DEFAULT '',
            date_paiement         TEXT    NOT NULL DEFAULT '',
            horodatage            TEXT    NOT NULL DEFAULT (datetime('now')),
            UNIQUE (fournisseur_normalise, numero_facture, type)
        )
        """
    )
    colonnes = [
        "id", "sha256", "fournisseur", "fournisseur_normalise", "fournisseur_brut",
        "numero_facture", "date_facture", "type", "montant_ht", "montant_tva_total",
        "montant_ttc", "ventilation_json", "source", "fichier_source",
        "fichier_archive", "facture_origine_id",
        "destinataire", "siren", "numero_tva", "iban",
    ]
    colonnes.extend(colonne for colonne in ("date_echeance", "date_paiement") if colonne in anciennes)
    colonnes.append("horodatage")
    cibles = list(colonnes)
    sources = list(colonnes)
    for colonne in ("date_echeance", "date_paiement"):
        if colonne not in anciennes:
            cibles.append(colonne)
            sources.append("''")
    connexion.execute(
        f"INSERT INTO factures_nouvelle ({', '.join(cibles)}) "
        f"SELECT {', '.join(sources)} FROM factures"
    )
    connexion.execute("DROP TABLE factures")
    connexion.execute("ALTER TABLE factures_nouvelle RENAME TO factures")
    connexion.execute(
        "CREATE INDEX IF NOT EXISTS idx_factures_date ON factures (date_facture)"
    )
    connexion.execute(
        "CREATE INDEX IF NOT EXISTS idx_factures_cle "
        "ON factures (fournisseur_normalise, numero_facture, type)"
    )


def _facture_depuis_ligne(ligne: sqlite3.Row) -> FactureEnBase:
    """Traduit une ligne de la table en objet lisible par le reste du code.

    Les anciennes lignes AVOIR peuvent porter des montants negatifs. Elles
    sont lues en valeur absolue : le signe est applique une seule fois, au
    moment de l'ecriture Excel, du FEC ou du bilan. La base n'est pas modifiee
    par cette lecture.
    """
    try:
        ventilation = json.loads(ligne["ventilation_json"] or "[]")
    except json.JSONDecodeError:
        ventilation = []
    avoir = ligne["type"] == "AVOIR"
    if avoir:
        ventilation = _ventilation_positive(ventilation)
    origine_brute = ligne["facture_origine_id"]
    return FactureEnBase(
        id=int(ligne["id"]),
        fournisseur=ligne["fournisseur"],
        fournisseur_normalise=ligne["fournisseur_normalise"],
        numero_facture=ligne["numero_facture"],
        date_facture=ligne["date_facture"],
        type=ligne["type"],
        montant_ht=abs(float(ligne["montant_ht"])) if avoir else float(ligne["montant_ht"]),
        montant_tva_total=(
            abs(float(ligne["montant_tva_total"])) if avoir else float(ligne["montant_tva_total"])
        ),
        montant_ttc=abs(float(ligne["montant_ttc"])) if avoir else float(ligne["montant_ttc"]),
        ventilation=ventilation,
        source=ligne["source"],
        fichier_archive=ligne["fichier_archive"],
        fournisseur_brut=str(
            ligne["fournisseur_brut"] or ligne["fournisseur"]
        ),
        facture_origine_id=(
            int(origine_brute) if origine_brute is not None else None
        ),
        sha256=str(ligne["sha256"] or ""),
        destinataire=str(ligne["destinataire"] or ""),
        siren=str(ligne["siren"] or ""),
        numero_tva=str(ligne["numero_tva"] or ""),
        iban=str(ligne["iban"] or ""),
        date_echeance=str(ligne["date_echeance"] or ""),
        date_paiement=str(ligne["date_paiement"] or ""),
    )


def sha256_fichier(chemin: Path | str) -> str:
    """Empreinte SHA-256 du contenu binaire du fichier."""
    digest = hashlib.sha256()
    with open(chemin, "rb") as flux:
        for bloc in iter(lambda: flux.read(1024 * 1024), b""):
            digest.update(bloc)
    return digest.hexdigest()


class BaseFactures:
    """Acces SQLite (connexion courte par operation, sure en mono-processus)."""

    def __init__(self, chemin: Path | str | None = None) -> None:
        self.chemin = Path(chemin) if chemin else DB_PATH
        self.chemin.parent.mkdir(parents=True, exist_ok=True)
        self._initialiser()

    # -- infrastructure -----------------------------------------------------
    @contextmanager
    def _connexion(self) -> Iterator[sqlite3.Connection]:
        """Connexion courte : validee a la sortie, puis fermee.

        `with sqlite3.connect(...)` valide bien la transaction mais ne ferme
        never la connexion : le fichier de la base restait verrouille sous
        Windows et les descripteurs s'accumulaient pendant un tri.
        """
        connexion = sqlite3.connect(self.chemin, timeout=5.0)
        try:
            connexion.row_factory = sqlite3.Row
            connexion.execute("PRAGMA busy_timeout = 5000")
            connexion.execute("PRAGMA foreign_keys = ON")
            with connexion:
                yield connexion
        finally:
            connexion.close()

    def _initialiser(self) -> None:
        with self._connexion() as connexion:
            connexion.executescript(_SCHEMA)
            colonnes = {
                str(ligne["name"])
                for ligne in connexion.execute("PRAGMA table_info(factures)")
            }
            if "fournisseur_brut" not in colonnes:
                # Anciennes bases : la forme juridique n'etait pas conservee.
                connexion.execute(
                    "ALTER TABLE factures ADD COLUMN fournisseur_brut "
                    "TEXT NOT NULL DEFAULT ''"
                )
                connexion.execute(
                    "UPDATE factures SET fournisseur_brut = fournisseur "
                    "WHERE fournisseur_brut = ''"
                )
            if "facture_origine_id" not in colonnes:
                # Anciennes bases : les avoirs n'etaient pas rattaches.
                connexion.execute(
                    "ALTER TABLE factures ADD COLUMN facture_origine_id INTEGER"
                )
            self._migrer_identite(connexion)
            _migrer_unicite_par_type(connexion)
            self._migrer_paiements(connexion)

    @staticmethod
    def _migrer_paiements(connexion: sqlite3.Connection) -> None:
        """Ajoute les colonnes de suivi des paiements aux anciennes bases."""
        for table, colonnes_attendues in (
            ("factures", ("date_echeance", "date_paiement")),
            ("factures_a_valider", ("date_echeance",)),
        ):
            colonnes = {
                str(ligne["name"])
                for ligne in connexion.execute(f"PRAGMA table_info({table})")
            }
            if not colonnes:
                continue
            for colonne in colonnes_attendues:
                if colonne not in colonnes:
                    connexion.execute(
                        f"ALTER TABLE {table} ADD COLUMN {colonne} TEXT NOT NULL DEFAULT ''"
                    )

    @staticmethod
    def _migrer_identite(connexion: sqlite3.Connection) -> None:
        """Ajoute les colonnes d'identite du fournisseur aux anciennes bases."""
        for table in ("factures", "factures_a_valider"):
            colonnes = {
                str(ligne["name"])
                for ligne in connexion.execute(f"PRAGMA table_info({table})")
            }
            for colonne in CHAMPS_IDENTITE:
                if colonne not in colonnes:
                    connexion.execute(
                        f"ALTER TABLE {table} ADD COLUMN {colonne} "
                        "TEXT NOT NULL DEFAULT ''"
                    )

    # -- verifications ------------------------------------------------------
    def facture_par_sha(self, empreinte: str) -> FactureEnBase | None:
        """Facture deja enregistree avec cette empreinte, ou None."""
        with self._connexion() as connexion:
            ligne = connexion.execute(
                "SELECT * FROM factures WHERE sha256 = ? LIMIT 1", (empreinte,)
            ).fetchone()
        return _facture_depuis_ligne(ligne) if ligne is not None else None

    def existe_sha256(self, empreinte: str) -> bool:
        return self.facture_par_sha(empreinte) is not None

    def facture_par_cle(
        self,
        fournisseur_normalise: str,
        numero_facture: str,
        type_facture: str | None = None,
    ) -> FactureEnBase | None:
        """Facture deja enregistree pour ce couple (fournisseur, numero).

        La comparaison ignore la casse, les espaces et la ponctuation : la
        meme facture relue par l'IA avec « FA-2026-001 » puis « FA 2026 001 »
        ne doit pas entrer deux fois. Avec `type_facture`, seule une ligne de
        ce type est retournee : un avoir peut porter le numero de sa facture.
        """
        cible = cle_numero(numero_facture)
        if not cible:
            return None
        type_filtre = _type_facture(type_facture)
        with self._connexion() as connexion:
            if type_filtre is None:
                lignes = connexion.execute(
                    "SELECT * FROM factures WHERE fournisseur_normalise = ?",
                    (fournisseur_normalise,),
                ).fetchall()
            else:
                lignes = connexion.execute(
                    "SELECT * FROM factures WHERE fournisseur_normalise = ? "
                    "AND type = ?",
                    (fournisseur_normalise, type_filtre),
                ).fetchall()
        for ligne in lignes:
            if cle_numero(ligne["numero_facture"]) == cible:
                return _facture_depuis_ligne(ligne)
        return None

    def existe_cle(
        self,
        fournisseur_normalise: str,
        numero_facture: str,
        type_facture: str | None = None,
    ) -> bool:
        """Vrai si ce couple (fournisseur, numero) est deja enregistre."""
        return (
            self.facture_par_cle(fournisseur_normalise, numero_facture, type_facture)
            is not None
        )

    def facture_origine(
        self, fournisseur_brut: str, numero_facture: str
    ) -> FactureEnBase | None:
        """Facture d'origine retrouvee par fournisseur et numero.

        Seule une ligne de type FACTURE est retournee : un avoir ne peut pas
        servir de facture d'origine.
        """
        candidate = self.facture_par_entite(fournisseur_brut, numero_facture, "FACTURE")
        if candidate is None or candidate.type != "FACTURE":
            return None
        if not meme_entite(
            candidate.fournisseur_brut or candidate.fournisseur, fournisseur_brut
        ):
            return None
        if self.collision_ambigue_numero(fournisseur_brut, numero_facture, "FACTURE"):
            return None
        return candidate

    def avoirs_lies(self, identifiant: int) -> list[FactureEnBase]:
        """Avoirs deja rattaches a cette facture d'origine."""
        with self._connexion() as connexion:
            lignes = connexion.execute(
                "SELECT * FROM factures "
                "WHERE type = 'AVOIR' AND facture_origine_id = ? "
                "ORDER BY date_facture ASC, id ASC",
                (int(identifiant),),
            ).fetchall()
        return [_facture_depuis_ligne(ligne) for ligne in lignes]

    def facture_par_entite(
        self,
        fournisseur_brut: str,
        numero_facture: str,
        type_facture: str | None = None,
    ) -> FactureEnBase | None:
        """Facture du meme fournisseur pour ce numero, forme juridique comprise.

        ACME SAS et ACME SARL partagent la cle de rangement ACME, mais pas le
        meme numero de facture : leurs factures ne sont pas des doublons.
        """
        base = normaliser_fournisseur(fournisseur_brut)
        existante = self.facture_par_cle(base, numero_facture, type_facture)
        if existante is not None and meme_entite(
            existante.fournisseur_brut or existante.fournisseur, fournisseur_brut
        ):
            return existante
        identite = identite_fournisseur(fournisseur_brut)
        if identite != base:
            autre = self.facture_par_cle(identite, numero_facture, type_facture)
            if autre is not None:
                return autre
        return None

    def identites_fournisseur(self, fournisseur_brut: str) -> dict[str, set[str]]:
        """Valeurs d'identite deja acceptees pour ce fournisseur."""
        with self._connexion() as connexion:
            lignes = connexion.execute(
                "SELECT fournisseur, fournisseur_brut, "
                "destinataire, siren, numero_tva, iban FROM factures"
            ).fetchall()
        connues: dict[str, set[str]] = {cle: set() for cle in CHAMPS_IDENTITE}
        for ligne in lignes:
            autre = str(ligne["fournisseur_brut"] or ligne["fournisseur"] or "")
            if not meme_entite(autre, fournisseur_brut):
                continue
            for cle in CHAMPS_IDENTITE:
                valeur = nettoyer_champ(cle, ligne[cle])
                if valeur:
                    connues[cle].add(valeur)
        return connues

    def facture_en_doublon(
        self,
        fournisseur_brut: str,
        numero_facture: str,
        type_facture: str = "FACTURE",
        *,
        entite_distincte: bool = False,
    ) -> FactureEnBase | None:
        """Facture enregistree qui fait doublon avec celle-ci, ou None.

        Si l'humain a confirme qu'une facture est une entite distincte d'une
        ancienne ligne sans forme juridique, seul un doublon de la meme entite
        (meme forme juridique) est refuse.
        """
        if entite_distincte and self.collision_ambigue_numero(
            fournisseur_brut, numero_facture, type_facture
        ):
            return self.facture_par_cle(
                identite_fournisseur(fournisseur_brut), numero_facture, type_facture
            )
        return self.facture_par_entite(fournisseur_brut, numero_facture, type_facture)

    def collision_ambigue_numero(
        self,
        fournisseur_brut: str,
        numero_facture: str,
        type_facture: str | None = "FACTURE",
    ) -> bool:
        """Vrai si une ancienne ligne sans forme juridique peut etre confondue.

        Les bases creees avant la colonne `fournisseur_brut` ne connaissent pas
        la forme juridique (SAS, SARL...). Une nouvelle facture ACME SARL avec
        le meme numero qu'une ancienne ligne ACME doit etre controlee a la main
        plutot que classee silencieusement en doublon.
        """
        base = normaliser_fournisseur(fournisseur_brut)
        existante = self.facture_par_cle(base, numero_facture, type_facture)
        if existante is None:
            return False
        ancien = existante.fournisseur_brut or existante.fournisseur
        return (
            not forme_juridique(ancien)
            and bool(forme_juridique(fournisseur_brut))
            and normaliser_fournisseur(ancien) == base
        )

    def collision_ambigue(self, facture: FactureExtraite) -> bool:
        """Vrai si une ancienne facture sans forme juridique peut etre confondue."""
        return self.collision_ambigue_numero(
            facture.fournisseur_brut, facture.numero_facture, _type_extrait(facture)
        )

    def cle_stockage(self, facture: FactureExtraite) -> str:
        """Cle a stocker pour cette facture, sans confondre deux entites."""
        base = normaliser_fournisseur(facture.fournisseur_brut)
        existante = self.facture_par_cle(
            base, facture.numero_facture, _type_extrait(facture)
        )
        if existante is not None and not meme_entite(
            existante.fournisseur_brut or existante.fournisseur,
            facture.fournisseur_brut,
        ):
            return identite_fournisseur(facture.fournisseur_brut)
        return base

    def cle_validation(self, facture: FactureExtraite) -> tuple[str, bool]:
        """Cle de stockage pour une facture validee par un humain.

        Si elle porte une forme juridique absente d'une ancienne facture au
        meme numero, l'humain a confirme qu'il s'agit d'une entite distincte.
        """
        if self.collision_ambigue(facture):
            return identite_fournisseur(facture.fournisseur_brut), True
        return self.cle_stockage(facture), False

    def verifier_doublon(
        self,
        empreinte: str,
        fournisseur_normalise: str,
        numero_facture: str,
        type_facture: str = "FACTURE",
    ) -> None:
        """Leve DoublonDetecte si l'un des verrous est deja pris.

        Une facture en attente de validation compte comme deja prise : le
        meme document ne doit pas etre enregistre deux fois.
        """
        if self.existe_sha256(empreinte):
            raise DoublonDetecte(f"empreinte SHA-256 deja enregistree ({empreinte[:16]}...)")
        if self.existe_cle(fournisseur_normalise, numero_facture, type_facture):
            raise DoublonDetecte(
                f"facture {numero_facture!r} deja enregistree pour {fournisseur_normalise!r}"
            )
        if self.facture_a_valider_par_sha(empreinte) is not None:
            raise DoublonDetecte(
                f"ce fichier est deja en attente de validation ({empreinte[:16]}...)"
            )

    # -- ecriture -----------------------------------------------------------
    def enregistrer(
        self,
        facture: FactureExtraite,
        empreinte: str,
        source: str,
        fichier_source: str,
        fichier_archive: str = "",
        facture_origine_id: int | None = None,
    ) -> int:
        """Insere une facture validee et retourne son id.

        Raises:
            DoublonDetecte: si l'un des deux verrous est viole (y compris en cas
                de concurrence, via la contrainte SQLite).
        """
        fournisseur_normalise = self.cle_stockage(facture)
        avoir = bool(facture.est_un_avoir or facture.type_document == "avoir")
        type_facture = "AVOIR" if avoir else "FACTURE"
        self.verifier_doublon(
            empreinte,
            fournisseur_normalise,
            facture.numero_facture,
            type_facture,
        )
        if (
            self.facture_a_valider_par_entite(
                facture.fournisseur_brut, facture.numero_facture, type_facture
            )
            is not None
        ):
            raise DoublonDetecte(
                f"facture {facture.numero_facture!r} deja en attente de validation "
                f"pour {fournisseur_normalise!r}"
            )
        valeurs = _valeurs_facture(
            facture,
            empreinte,
            source,
            fichier_source,
            fichier_archive,
            facture_origine_id,
            fournisseur_normalise,
        )
        try:
            with self._connexion() as connexion:
                curseur = connexion.execute(_SQL_INSERT_FACTURE, valeurs)
                return int(curseur.lastrowid or 0)
        except sqlite3.IntegrityError as exc:
            # Seule une violation d'unicite est un doublon : une autre erreur
            # (valeur interdite, colonne obligatoire...) ne doit pas faire
            # classer la facture dans « doublons_ignores ».
            if "UNIQUE" in str(exc).upper():
                raise DoublonDetecte(f"contrainte d'unicite SQLite : {exc}") from exc
            raise

    def definir_archive(self, identifiant: int, chemin_relatif: str) -> None:
        with self._connexion() as connexion:
            connexion.execute(
                "UPDATE factures SET fichier_archive = ? WHERE id = ?",
                (chemin_relatif, identifiant),
            )

    # -- factures en attente de validation humaine --------------------------
    def enregistrer_a_valider(
        self,
        facture: FactureExtraite,
        empreinte: str,
        source: str,
        fichier_source: str,
        motifs: list[str],
        fichier_archive: str = "",
    ) -> int:
        """Range une facture hors comptabilite, en attente d'une decision.

        Le PDF reste dans `A_VERIFIER/` : son chemin est conserve dans
        `fichier_archive` jusqu'a la validation ou le refus.
        """
        fournisseur_normalise = self.cle_stockage(facture)
        avoir = bool(facture.est_un_avoir or facture.type_document == "avoir")
        type_facture = "AVOIR" if avoir else "FACTURE"
        identite = champs_identite(facture)
        if self.facture_a_valider_par_sha(empreinte) is not None:
            raise DoublonDetecte(
                f"ce fichier est deja en attente de validation ({empreinte[:16]}...)"
            )
        if (
            self.facture_a_valider_par_entite(
                facture.fournisseur_brut, facture.numero_facture, type_facture
            )
            is not None
        ):
            raise DoublonDetecte(
                f"facture {facture.numero_facture!r} deja en attente de validation "
                f"pour {fournisseur_normalise!r}"
            )
        ventilation = [
            {
                "taux": ligne.taux,
                "base_ht": abs(ligne.base_ht) if avoir else ligne.base_ht,
                "montant_tva": abs(ligne.montant_tva) if avoir else ligne.montant_tva,
            }
            for ligne in facture.ventilation_tva
        ]
        try:
            with self._connexion() as connexion:
                curseur = connexion.execute(
                    """
                    INSERT INTO factures_a_valider (
                        sha256, fournisseur, fournisseur_normalise, fournisseur_brut,
                        numero_facture, date_facture, date_echeance, type, type_document,
                        est_un_avoir, montant_ht, montant_tva_total, montant_ttc,
                        ventilation_json, source, fichier_source, fichier_archive,
                        motifs_json, devise, autoliquidation, numero_facture_origine,
                        destinataire, siren, numero_tva, iban
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        empreinte,
                        normaliser_fournisseur(facture.fournisseur_brut),
                        fournisseur_normalise,
                        facture.fournisseur_brut,
                        facture.numero_facture,
                        facture.date_facture,
                        "" if avoir else str(facture.date_echeance or ""),
                        type_facture,
                        str(facture.type_document or "facture"),
                        1 if avoir else 0,
                        round(abs(facture.montant_ht) if avoir else facture.montant_ht, 2),
                        round(
                            abs(facture.montant_tva_total)
                            if avoir
                            else facture.montant_tva_total,
                            2,
                        ),
                        round(abs(facture.montant_ttc) if avoir else facture.montant_ttc, 2),
                        json.dumps(ventilation, ensure_ascii=False),
                        source,
                        fichier_source,
                        fichier_archive,
                        json.dumps([str(motif) for motif in motifs], ensure_ascii=False),
                        str(facture.devise or "EUR"),
                        1 if facture.autoliquidation else 0,
                        str(facture.numero_facture_origine or ""),
                        identite["destinataire"],
                        identite["siren"],
                        identite["numero_tva"],
                        identite["iban"],
                    ),
                )
                return int(curseur.lastrowid or 0)
        except sqlite3.IntegrityError as exc:
            if "UNIQUE" in str(exc).upper():
                raise DoublonDetecte(f"contrainte d'unicite SQLite : {exc}") from exc
            raise

    def factures_a_valider(self) -> list[FactureAValider]:
        """Factures en attente, les plus recentes d'abord."""
        with self._connexion() as connexion:
            lignes = connexion.execute(
                "SELECT * FROM factures_a_valider "
                "ORDER BY horodatage DESC, id DESC"
            ).fetchall()
        return [_facture_a_valider_depuis_ligne(ligne) for ligne in lignes]

    def facture_a_valider(self, identifiant: int) -> FactureAValider | None:
        with self._connexion() as connexion:
            ligne = connexion.execute(
                "SELECT * FROM factures_a_valider WHERE id = ?", (int(identifiant),)
            ).fetchone()
        return _facture_a_valider_depuis_ligne(ligne) if ligne is not None else None

    def facture_a_valider_par_sha(self, empreinte: str) -> FactureAValider | None:
        with self._connexion() as connexion:
            ligne = connexion.execute(
                "SELECT * FROM factures_a_valider WHERE sha256 = ? LIMIT 1",
                (empreinte,),
            ).fetchone()
        return _facture_a_valider_depuis_ligne(ligne) if ligne is not None else None

    def facture_a_valider_par_entite(
        self,
        fournisseur_brut: str,
        numero_facture: str,
        type_facture: str | None = None,
        *,
        exclure_id: int | None = None,
    ) -> FactureAValider | None:
        """Facture en attente du meme fournisseur (entite comprise) et numero."""
        cible = cle_numero(numero_facture)
        if not cible:
            return None
        type_filtre = _type_facture(type_facture)
        with self._connexion() as connexion:
            lignes = connexion.execute(
                "SELECT * FROM factures_a_valider ORDER BY horodatage DESC, id DESC"
            ).fetchall()
        for ligne in lignes:
            if exclure_id is not None and int(ligne["id"]) == int(exclure_id):
                continue
            if type_filtre is not None and ligne["type"] != type_filtre:
                continue
            if cle_numero(ligne["numero_facture"]) != cible:
                continue
            autre = str(ligne["fournisseur_brut"] or ligne["fournisseur"] or "")
            if meme_entite(autre, fournisseur_brut):
                return _facture_a_valider_depuis_ligne(ligne)
        return None

    def noms_pdf_a_valider(self) -> set[str]:
        """Noms des PDF de `A_VERIFIER/` portés par une facture en attente."""
        with self._connexion() as connexion:
            lignes = connexion.execute(
                "SELECT fichier_archive, fichier_source FROM factures_a_valider"
            ).fetchall()
        noms: set[str] = set()
        for ligne in lignes:
            archive = str(ligne["fichier_archive"] or "").strip()
            source = str(ligne["fichier_source"] or "").strip()
            nom = Path(archive).name if archive else Path(source).name
            if nom:
                noms.add(nom)
        return noms

    def compter_a_valider(self) -> int:
        with self._connexion() as connexion:
            return int(
                connexion.execute("SELECT COUNT(*) FROM factures_a_valider").fetchone()[0]
            )

    def valider_a_valider(
        self,
        identifiant: int,
        facture: FactureExtraite,
        *,
        empreinte: str,
        fichier_archive: str = "",
        facture_origine_id: int | None = None,
    ) -> int:
        """Enregistre la facture validee et retire la ligne en attente.

        Les deux ecritures se font dans la meme transaction : une facture ne
        peut pas etre comptabilisee tout en restant en attente.
        """
        with self._connexion() as connexion:
            ligne = connexion.execute(
                "SELECT * FROM factures_a_valider WHERE id = ?", (int(identifiant),)
            ).fetchone()
            if ligne is None:
                raise DoublonDetecte("Cette facture n'est plus en attente de validation.")
            en_attente = _facture_a_valider_depuis_ligne(ligne)
            normalise, _ = self.cle_validation(facture)
            avoir = bool(facture.est_un_avoir or facture.type_document == "avoir")
            type_facture = "AVOIR" if avoir else "FACTURE"
            if connexion.execute(
                "SELECT 1 FROM factures WHERE sha256 = ? LIMIT 1", (empreinte,)
            ).fetchone():
                raise DoublonDetecte(
                    f"facture {facture.numero_facture!r} deja enregistree"
                )
            for existante in connexion.execute(
                "SELECT numero_facture FROM factures "
                "WHERE fournisseur_normalise = ? AND type = ?",
                (normalise, type_facture),
            ).fetchall():
                if cle_numero(existante["numero_facture"]) == cle_numero(
                    facture.numero_facture
                ):
                    raise DoublonDetecte(
                        f"facture {facture.numero_facture!r} deja enregistree"
                    )
            valeurs = _valeurs_facture(
                facture,
                empreinte,
                en_attente.source,
                en_attente.fichier_source,
                fichier_archive,
                facture_origine_id,
                normalise,
            )
            try:
                curseur = connexion.execute(_SQL_INSERT_FACTURE, valeurs)
            except sqlite3.IntegrityError as exc:
                if "UNIQUE" in str(exc).upper():
                    raise DoublonDetecte(
                        f"contrainte d'unicite SQLite : {exc}"
                    ) from exc
                raise
            connexion.execute(
                "DELETE FROM factures_a_valider WHERE id = ?", (int(identifiant),)
            )
            return int(curseur.lastrowid or 0)

    def supprimer_a_valider(self, identifiant: int) -> bool:
        """Retire une facture en attente (apres refus ou validation)."""
        with self._connexion() as connexion:
            curseur = connexion.execute(
                "DELETE FROM factures_a_valider WHERE id = ?", (int(identifiant),)
            )
            return curseur.rowcount > 0

    # -- lecture ------------------------------------------------------------
    def toutes_les_factures(self) -> list[FactureEnBase]:
        """Factures triees par date croissante puis fournisseur et numero."""
        with self._connexion() as connexion:
            lignes = connexion.execute(
                "SELECT * FROM factures "
                "ORDER BY date_facture ASC, fournisseur_normalise ASC, numero_facture ASC"
            ).fetchall()

        return [_facture_depuis_ligne(ligne) for ligne in lignes]

    def obtenir(self, identifiant: int) -> FactureEnBase | None:
        """Une facture par son identifiant, ou None si elle n'existe plus."""
        with self._connexion() as connexion:
            ligne = connexion.execute(
                "SELECT * FROM factures WHERE id = ?", (int(identifiant),)
            ).fetchone()
        return _facture_depuis_ligne(ligne) if ligne is not None else None

    def compter(self) -> int:
        with self._connexion() as connexion:
            return int(connexion.execute("SELECT COUNT(*) FROM factures").fetchone()[0])

    # -- correction et annulation -------------------------------------------
    def mettre_a_jour(
        self,
        identifiant: int,
        *,
        fournisseur: str,
        fournisseur_normalise: str,
        numero_facture: str,
        date_facture: str,
        type_facture: str,
        montant_ht: float,
        montant_tva_total: float,
        montant_ttc: float,
        ventilation: list[dict[str, Any]],
        date_echeance: str | None = None,
        date_paiement: str | None = None,
    ) -> None:
        """Remplace les informations d'une facture deja enregistree.

        `date_echeance` et `date_paiement` sont facultatifs : None conserve la
        valeur deja en base. Un avoir n'a jamais de date d'echeance ni de date
        de paiement.
        """
        avoir = type_facture == "AVOIR"
        type_facture = "AVOIR" if avoir else "FACTURE"
        if avoir:
            montant_ht = abs(montant_ht)
            montant_tva_total = abs(montant_tva_total)
            montant_ttc = abs(montant_ttc)
            ventilation = _ventilation_positive(ventilation)
            date_echeance = ""
            date_paiement = ""
        affectations = [
            "fournisseur = ?",
            "fournisseur_normalise = ?",
            "fournisseur_brut = ?",
            "numero_facture = ?",
            "date_facture = ?",
            "type = ?",
            "montant_ht = ?",
            "montant_tva_total = ?",
            "montant_ttc = ?",
            "ventilation_json = ?",
        ]
        valeurs: list[Any] = [
            fournisseur,
            fournisseur_normalise,
            fournisseur,
            numero_facture,
            date_facture,
            type_facture,
            round(montant_ht, 2),
            round(montant_tva_total, 2),
            round(montant_ttc, 2),
            json.dumps(ventilation, ensure_ascii=False),
        ]
        if date_echeance is not None:
            affectations.append("date_echeance = ?")
            valeurs.append(str(date_echeance))
        if date_paiement is not None:
            affectations.append("date_paiement = ?")
            valeurs.append(str(date_paiement))
        valeurs.append(int(identifiant))
        try:
            with self._connexion() as connexion:
                connexion.execute(
                    f"UPDATE factures SET {', '.join(affectations)} WHERE id = ?",
                    tuple(valeurs),
                )
        except sqlite3.IntegrityError as exc:
            if "UNIQUE" in str(exc).upper():
                raise DoublonDetecte(f"contrainte d'unicite SQLite : {exc}") from exc
            raise

    def mettre_a_jour_paiement(
        self, identifiant: int, *, date_echeance: str, date_paiement: str
    ) -> None:
        """Met a jour uniquement l'echeance et la date de paiement."""
        with self._connexion() as connexion:
            connexion.execute(
                "UPDATE factures SET date_echeance = ?, date_paiement = ? WHERE id = ?",
                (str(date_echeance or ""), str(date_paiement or ""), int(identifiant)),
            )

    def supprimer(self, identifiant: int) -> bool:
        """Retire une facture de la base. Retourne True si elle existait."""
        with self._connexion() as connexion:
            curseur = connexion.execute(
                "DELETE FROM factures WHERE id = ?", (int(identifiant),)
            )
            return curseur.rowcount > 0

    def iter_ventilation(self) -> Iterator[tuple[str, float, float, float]]:
        """Genere (mois AAAA-MM, taux, base_ht, montant_tva) pour chaque ligne."""
        for facture in self.toutes_les_factures():
            signe = -1.0 if facture.type == "AVOIR" else 1.0
            mois = facture.date_facture[:7]
            if not facture.ventilation:
                yield mois, 0.0, signe * facture.montant_ht, signe * facture.montant_tva_total
                continue
            for ligne in facture.ventilation:
                yield (
                    mois,
                    float(ligne.get("taux", 0.0)),
                    signe * float(ligne.get("base_ht", 0.0)),
                    signe * float(ligne.get("montant_tva", 0.0)),
                )
