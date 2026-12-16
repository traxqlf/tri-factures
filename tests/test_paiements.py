"""Tests du suivi des paiements : echeance, statut et date de paiement."""

from __future__ import annotations

import sqlite3
from datetime import date, timedelta
from pathlib import Path

import pytest
from test_extractor import _facture, _xml_cii, _xml_ubl

from src import corrections, extractor, paiements, validation
from src.config import Chemins
from src.database import BaseFactures, FactureEnBase
from src.extractor import FactureExtraite


def _facture_en_base(**valeurs: object) -> FactureEnBase:
    base: dict[str, object] = {
        "id": 1,
        "fournisseur": "ACME SARL",
        "fournisseur_normalise": "ACME",
        "numero_facture": "F-2026-001",
        "date_facture": "2026-01-15",
        "type": "FACTURE",
        "montant_ht": 100.0,
        "montant_tva_total": 20.0,
        "montant_ttc": 120.0,
        "ventilation": [{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}],
        "source": "test",
        "fichier_archive": "",
    }
    base.update(valeurs)
    return FactureEnBase(**base)  # type: ignore[arg-type]


# ---------------------------------------------------------------------------
# Extraction de la date d'echeance
# ---------------------------------------------------------------------------


def test_extractor_echeance_valide_ou_vide() -> None:
    assert _facture().date_echeance == ""
    assert _facture(date_echeance="15/02/2026").date_echeance == "2026-02-15"
    assert _facture(date_echeance="2026-02-15").date_echeance == "2026-02-15"
    for valeur in ("", "   ", "inconnue", "31/02/2026", None, "n/a", "-"):
        assert _facture(date_echeance=valeur).date_echeance == ""
    schema = FactureExtraite.model_json_schema()["properties"]
    assert "date_echeance" in schema


def test_extractor_echeance_cii_et_ubl() -> None:
    cii = _xml_cii().replace(
        b"<ram:ApplicableHeaderTradeSettlement>",
        b"<ram:ApplicableHeaderTradeSettlement>"
        b"<ram:DueDateDateTime>"
        b"<udt:DateTimeString format='102'>20260315</udt:DateTimeString>"
        b"</ram:DueDateDateTime>",
    )
    facture = extractor.extraire_depuis_xml(cii)
    assert facture is not None
    assert facture.date_echeance == "2026-03-15"
    assert extractor.extraire_depuis_xml(_xml_cii()).date_echeance == ""  # type: ignore[union-attr]

    ubl = _xml_ubl().replace(
        b"</IssueDate>", b"</IssueDate><DueDate>2026-03-20</DueDate>"
    )
    facture_ubl = extractor.extraire_depuis_xml(ubl)
    assert facture_ubl is not None
    assert facture_ubl.date_echeance == "2026-03-20"

    ubl_paiement = _xml_ubl().replace(
        b"</IssueDate>", b"</IssueDate><PaymentDueDate>2026-03-25</PaymentDueDate>"
    )
    facture_paiement = extractor.extraire_depuis_xml(ubl_paiement)
    assert facture_paiement is not None
    assert facture_paiement.date_echeance == "2026-03-25"


def test_prompt_ia_demande_l_echeance() -> None:
    assert "date_echeance" in extractor._PROMPT
    assert "date limite de paiement" in extractor._PROMPT


# ---------------------------------------------------------------------------
# Base SQLite
# ---------------------------------------------------------------------------


def test_base_enregistre_echeance_et_paiement(
    base: BaseFactures, facture: FactureExtraite
) -> None:
    avec_echeance = facture.model_copy(update={"date_echeance": "2026-01-31"})
    identifiant = base.enregistrer(avec_echeance, "a" * 64, "test", "f.pdf")
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert lue.date_echeance == "2026-01-31"
    assert lue.date_paiement == ""

    base.mettre_a_jour_paiement(
        identifiant, date_echeance="2026-02-15", date_paiement="2026-02-10"
    )
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert (lue.date_echeance, lue.date_paiement) == ("2026-02-15", "2026-02-10")

    base.mettre_a_jour_paiement(identifiant, date_echeance="2026-02-15", date_paiement="")
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert lue.date_paiement == ""
    assert lue.date_echeance == "2026-02-15"


def test_base_avoir_n_a_pas_de_suivi_de_paiement(
    base: BaseFactures, avoir: FactureExtraite
) -> None:
    avoir_date = avoir.model_copy(update={"date_echeance": "2026-03-01"})
    identifiant = base.enregistrer(avoir_date, "b" * 64, "test", "avoir.pdf")
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert lue.date_echeance == ""
    assert lue.date_paiement == ""


def test_base_mettre_a_jour_conserve_ou_efface_le_paiement(
    base: BaseFactures, facture: FactureExtraite
) -> None:
    identifiant = base.enregistrer(facture, "c" * 64, "test", "f.pdf")
    base.mettre_a_jour_paiement(
        identifiant, date_echeance="2026-01-31", date_paiement="2026-02-01"
    )
    communs: dict[str, object] = {
        "fournisseur": "ACME SARL",
        "fournisseur_normalise": "ACME",
        "numero_facture": "F-2026-001",
        "date_facture": "2026-01-15",
        "montant_ht": 100.0,
        "montant_tva_total": 20.0,
        "montant_ttc": 120.0,
        "ventilation": [{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}],
    }
    base.mettre_a_jour(identifiant, type_facture="FACTURE", **communs)  # type: ignore[arg-type]
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert (lue.date_echeance, lue.date_paiement) == ("2026-01-31", "2026-02-01")

    base.mettre_a_jour(
        identifiant,
        type_facture="AVOIR",
        date_echeance="2026-03-01",
        date_paiement="2026-03-02",
        **communs,  # type: ignore[arg-type]
    )
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert lue.type == "AVOIR"
    assert lue.date_echeance == ""
    assert lue.date_paiement == ""


def test_echeance_conservee_pendant_la_validation(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    avec_echeance = facture.model_copy(update={"date_echeance": "2026-01-31"})
    identifiant = base.enregistrer_a_valider(
        avec_echeance, "9" * 64, "test", "f.pdf", ["Montant élevé"]
    )
    en_attente = base.facture_a_valider(identifiant)
    assert en_attente is not None
    assert en_attente.date_echeance == "2026-01-31"
    assert en_attente.vers_facture().date_echeance == "2026-01-31"

    capturees: list[FactureExtraite] = []

    def faux_finaliser(
        _chemins: Chemins,
        _base: BaseFactures,
        _en_attente: object,
        facture_corrigee: FactureExtraite,
    ) -> tuple[bool, str]:
        capturees.append(facture_corrigee)
        return True, "ok"

    monkeypatch.setattr(validation, "_finaliser", faux_finaliser)
    ok, _ = validation.corriger_et_valider(
        chemins, identifiant, "ACME SARL", "F-2026-001", "2026-01-15", "120,00"
    )
    assert ok is True
    assert capturees[-1].date_echeance == "2026-01-31"

    id_valide = base.valider_a_valider(
        identifiant,
        avec_echeance,
        empreinte="9" * 64,
        fichier_archive="archive.pdf",
    )
    lue = base.obtenir(id_valide)
    assert lue is not None
    assert lue.date_echeance == "2026-01-31"
    assert lue.date_paiement == ""


def test_base_migre_les_colonnes_de_paiement(tmp_path: Path) -> None:
    chemin = tmp_path / "ancienne.db"
    connexion = sqlite3.connect(chemin)
    connexion.executescript(
        """
        CREATE TABLE factures (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sha256 TEXT NOT NULL UNIQUE,
            fournisseur TEXT NOT NULL,
            fournisseur_normalise TEXT NOT NULL,
            fournisseur_brut TEXT NOT NULL DEFAULT '',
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
            facture_origine_id INTEGER,
            destinataire TEXT NOT NULL DEFAULT '',
            siren TEXT NOT NULL DEFAULT '',
            numero_tva TEXT NOT NULL DEFAULT '',
            iban TEXT NOT NULL DEFAULT '',
            horodatage TEXT NOT NULL DEFAULT (datetime('now')),
            UNIQUE (fournisseur_normalise, numero_facture, type)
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
        CREATE TABLE factures_a_valider (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sha256 TEXT NOT NULL UNIQUE,
            fournisseur TEXT NOT NULL,
            fournisseur_normalise TEXT NOT NULL,
            fournisseur_brut TEXT NOT NULL DEFAULT '',
            numero_facture TEXT NOT NULL,
            date_facture TEXT NOT NULL,
            type TEXT NOT NULL,
            type_document TEXT NOT NULL DEFAULT 'facture',
            est_un_avoir INTEGER NOT NULL DEFAULT 0,
            montant_ht REAL NOT NULL,
            montant_tva_total REAL NOT NULL,
            montant_ttc REAL NOT NULL,
            ventilation_json TEXT NOT NULL DEFAULT '[]',
            source TEXT NOT NULL,
            fichier_source TEXT NOT NULL,
            fichier_archive TEXT NOT NULL DEFAULT '',
            motifs_json TEXT NOT NULL DEFAULT '[]',
            devise TEXT NOT NULL DEFAULT 'EUR',
            autoliquidation INTEGER NOT NULL DEFAULT 0,
            numero_facture_origine TEXT NOT NULL DEFAULT '',
            destinataire TEXT NOT NULL DEFAULT '',
            siren TEXT NOT NULL DEFAULT '',
            numero_tva TEXT NOT NULL DEFAULT '',
            iban TEXT NOT NULL DEFAULT '',
            horodatage TEXT NOT NULL DEFAULT (datetime('now'))
        );
        INSERT INTO factures_a_valider (
            sha256, fournisseur, fournisseur_normalise, numero_facture,
            date_facture, type, montant_ht, montant_tva_total, montant_ttc,
            ventilation_json, source, fichier_source, motifs_json
        ) VALUES (
            'bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb',
            'ACME', 'ACME', 'F-2', '2026-01-16', 'FACTURE', 100, 20, 120,
            '[]', 'test', 'g.pdf', '["Montant élevé"]'
        );
        """
    )
    connexion.commit()
    connexion.close()

    base = BaseFactures(chemin)
    factures = base.toutes_les_factures()
    assert len(factures) == 1
    assert factures[0].date_echeance == ""
    assert factures[0].date_paiement == ""
    en_attente = base.facture_a_valider(1)
    assert en_attente is not None
    assert en_attente.date_echeance == ""
    avec_echeance = base.facture_a_valider_par_sha(
        "bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb"
    )
    assert avec_echeance is not None
    assert avec_echeance.date_echeance == ""
    with sqlite3.connect(chemin) as controle:
        colonnes = {ligne[1] for ligne in controle.execute("PRAGMA table_info(factures)")}
        colonnes_valider = {
            ligne[1] for ligne in controle.execute("PRAGMA table_info(factures_a_valider)")
        }
    assert {"date_echeance", "date_paiement"} <= colonnes
    assert "date_echeance" in colonnes_valider

    base.mettre_a_jour_paiement(
        factures[0].id, date_echeance="2026-01-31", date_paiement="2026-02-01"
    )
    assert base.obtenir(factures[0].id).date_paiement == "2026-02-01"  # type: ignore[union-attr]


# ---------------------------------------------------------------------------
# Module paiements
# ---------------------------------------------------------------------------


def test_statut_echeance_et_jours_de_retard() -> None:
    reference = date(2026, 3, 15)
    echeance = "2026-03-10"
    impayee = _facture_en_base(date_echeance=echeance)
    assert paiements.est_en_retard(impayee, reference) is True
    assert paiements.jours_retard(impayee, reference) == 5
    assert paiements.statut(impayee, reference) == "en_retard"

    aujourd_hui = _facture_en_base(date_echeance="2026-03-15")
    assert paiements.est_en_retard(aujourd_hui, reference) is False
    assert paiements.statut(aujourd_hui, reference) == "a_payer"

    future = _facture_en_base(date_echeance="2026-03-20")
    assert paiements.est_en_retard(future, reference) is False
    assert paiements.jours_retard(future, reference) == 0

    payee = _facture_en_base(date_echeance=echeance, date_paiement="2026-03-11")
    assert paiements.est_en_retard(payee, reference) is False
    assert paiements.statut(payee, reference) == "payee"

    sans_echeance = _facture_en_base()
    assert paiements.est_en_retard(sans_echeance, reference) is False
    assert paiements.statut(sans_echeance, reference) == "a_payer"

    avoir = _facture_en_base(type="AVOIR", date_echeance=echeance)
    assert paiements.est_en_retard(avoir, reference) is False
    assert paiements.statut(avoir, reference) == "avoir"


def test_analyser_factures_echues_non_payees(
    chemins: Chemins, base: BaseFactures
) -> None:
    archives = Path(chemins.archives)
    archives.mkdir(parents=True, exist_ok=True)
    pdf = archives / "facture.pdf"
    pdf.write_bytes(b"%PDF-1.4")
    reference = date(2026, 3, 15)

    def ajouter(
        numero: str,
        montant: float,
        *,
        echeance: str = "",
        paiement: str = "",
        avoir: bool = False,
        archive: str = "",
    ) -> int:
        modele = _facture(
            fournisseur_brut="ACME SARL",
            numero_facture=numero,
            montant_ht=montant,
            montant_tva_total=0.0,
            montant_ttc=montant,
            est_un_avoir=avoir,
            type_document="avoir" if avoir else "facture",
            date_echeance=echeance,
        )
        identifiant = base.enregistrer(
            modele, f"{numero:0>64}"[:64].replace(" ", "0"), "test", "f.pdf"
        )
        if archive:
            base.definir_archive(identifiant, archive)
        if echeance or paiement:
            base.mettre_a_jour_paiement(
                identifiant, date_echeance=echeance, date_paiement=paiement
            )
        return identifiant

    recente = ajouter("F-2", 200.0, echeance="2026-03-01", archive=str(pdf.resolve()))
    ancienne = ajouter("F-1", 100.0, echeance="2026-02-01", archive="absent.pdf")
    ajouter("F-3", 300.0, echeance="2026-02-01", paiement="2026-02-10")
    ajouter("F-4", 400.0, echeance="2026-03-20")
    ajouter("F-5", 500.0)
    ajouter("AV-1", 50.0, echeance="2026-02-01", avoir=True)

    resultat = paiements.analyser(chemins, aujourd_hui=reference)
    assert resultat["total"] == 2
    assert resultat["montant_total"] == 300.0
    assert [ligne["id"] for ligne in resultat["factures"]] == [ancienne, recente]
    premiere = resultat["factures"][0]
    assert premiere["fournisseur"] == "ACME"
    assert premiere["numero"] == "F-1"
    assert premiere["date_echeance"] == "2026-02-01"
    assert premiere["jours_retard"] == 42
    assert premiere["montant"] == 100.0
    assert premiere["a_pdf"] is False
    seconde = resultat["factures"][1]
    assert seconde["jours_retard"] == 14
    assert seconde["a_pdf"] is True



def test_analyser_sans_base(chemins: Chemins) -> None:
    resultat = paiements.analyser(chemins)
    assert resultat == {"total": 0, "montant_total": 0.0, "factures": []}


# ---------------------------------------------------------------------------
# Corrections
# ---------------------------------------------------------------------------


def test_lire_dates_echeance_et_paiement() -> None:
    aujourd_hui = date.today()
    assert corrections.lire_date_echeance("") == ""
    assert corrections.lire_date_echeance("   ") == ""
    assert corrections.lire_date_echeance("15/03/2026") == "2026-03-15"
    assert corrections.lire_date_echeance("mauvaise") is None
    lointaine = aujourd_hui + timedelta(days=800)
    assert corrections.lire_date_echeance(lointaine.isoformat()) == lointaine.isoformat()
    assert (
        corrections.lire_date_echeance(lointaine.strftime("%d/%m/%Y"))
        == lointaine.isoformat()
    )

    hier = (aujourd_hui - timedelta(days=1)).isoformat()
    demain = (aujourd_hui + timedelta(days=1)).isoformat()
    assert corrections.lire_date_paiement("") == ""
    assert corrections.lire_date_paiement(hier) == hier
    assert corrections.lire_date_paiement(aujourd_hui.isoformat()) == aujourd_hui.isoformat()
    assert corrections.lire_date_paiement(demain) is None
    assert corrections.lire_date_paiement("mauvaise") is None


def test_modifier_echeance_et_paiement(
    chemins: Chemins, base: BaseFactures, facture: FactureExtraite
) -> None:
    identifiant = base.enregistrer(facture, "d" * 64, "test", "f.pdf")
    args = (identifiant, "ACME SARL", "F-2026-001", "2026-01-15", "120,00")

    ok, message = corrections.modifier(
        chemins, *args, "FACTURE", "", "2026-01-31", "2026-02-01"
    )
    assert ok is True, message
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert (lue.date_echeance, lue.date_paiement) == ("2026-01-31", "2026-02-01")

    refus, message = corrections.modifier(
        chemins, *args, "FACTURE", "", "date fausse", ""
    )
    assert refus is False
    assert "échéance" in message

    demain = (date.today() + timedelta(days=1)).isoformat()
    refus, message = corrections.modifier(chemins, *args, "FACTURE", "", "", demain)
    assert refus is False
    assert "paiement" in message
    assert base.obtenir(identifiant).date_paiement == "2026-02-01"  # type: ignore[union-attr]

    # Sans les arguments de paiement, les valeurs enregistrees sont conservees.
    ok, _ = corrections.modifier(chemins, *args)
    assert ok is True
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert (lue.date_echeance, lue.date_paiement) == ("2026-01-31", "2026-02-01")

    # Une chaine vide efface la date.
    ok, _ = corrections.modifier(chemins, *args, "FACTURE", "", "", "")
    assert ok is True
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert (lue.date_echeance, lue.date_paiement) == ("", "")

    # Un avoir n'a pas de suivi de paiement.
    ok, _ = corrections.modifier(chemins, *args, "FACTURE", "", "2026-01-31", "2026-02-01")
    assert ok is True
    ok, _ = corrections.modifier(chemins, *args, "AVOIR")
    assert ok is True
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert lue.type == "AVOIR"
    assert (lue.date_echeance, lue.date_paiement) == ("", "")


def test_modifier_paiement(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureExtraite,
    avoir: FactureExtraite,
) -> None:
    identifiant = base.enregistrer(facture, "e" * 64, "test", "f.pdf")
    id_avoir = base.enregistrer(avoir, "f" * 64, "test", "avoir.pdf")

    ok, message = corrections.modifier_paiement(
        chemins, identifiant, "2026-01-31", "2026-02-01"
    )
    assert ok is True
    assert "01/02/2026" in message
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert (lue.date_echeance, lue.date_paiement) == ("2026-01-31", "2026-02-01")

    ok, message = corrections.modifier_paiement(chemins, identifiant, "2026-01-31", "")
    assert ok is True
    assert "à payer" in message
    lue = base.obtenir(identifiant)
    assert lue is not None
    assert (lue.date_echeance, lue.date_paiement) == ("2026-01-31", "")

    demain = (date.today() + timedelta(days=1)).isoformat()
    ok, message = corrections.modifier_paiement(chemins, identifiant, "", demain)
    assert ok is False
    assert "paiement" in message
    ok, message = corrections.modifier_paiement(chemins, identifiant, "n'importe quoi", "")
    assert ok is False
    assert "échéance" in message

    ok, message = corrections.modifier_paiement(chemins, id_avoir, "", "2026-02-01")
    assert ok is False
    assert "avoir" in message
    assert base.obtenir(id_avoir).date_paiement == ""  # type: ignore[union-attr]

    ok, _ = corrections.modifier_paiement(chemins, 999, "", "")
    assert ok is False
