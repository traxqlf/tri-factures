"""Tests du validateur TVA partage par le pipeline et l'export comptable."""

from __future__ import annotations

from types import SimpleNamespace

import pytest

from src import tva


def test_ventilation_valide_multi_taux() -> None:
    assert (
        tva.anomalies_ventilation(
            100.0,
            16.0,
            [
                {"taux": 20.0, "base_ht": 60.0, "montant_tva": 12.0},
                {"taux": 10.0, "base_ht": 40.0, "montant_tva": 4.0},
            ],
        )
        == []
    )


def test_somme_des_bases_fausse() -> None:
    anomalies = tva.anomalies_ventilation(
        100.0,
        16.0,
        [
            {"taux": 20.0, "base_ht": 40.0, "montant_tva": 8.0},
            {"taux": 20.0, "base_ht": 40.0, "montant_tva": 8.0},
        ],
    )
    assert any("somme des bases" in anomalie for anomalie in anomalies)


def test_calcul_base_taux_faux() -> None:
    anomalies = tva.anomalies_ventilation(
        100.0,
        10.0,
        [{"taux": 20.0, "base_ht": 100.0, "montant_tva": 10.0}],
    )
    assert any("Ventilation TVA 1 incohérente" in anomalie for anomalie in anomalies)


def test_tva_sans_detail() -> None:
    anomalies = tva.anomalies_ventilation(100.0, 20.0, [])
    assert any("Ventilation TVA absente" in anomalie for anomalie in anomalies)


def test_centime_de_tva_sans_detail() -> None:
    anomalies = tva.anomalies_ventilation(100.0, 0.01, [])
    assert any("Ventilation TVA absente" in anomalie for anomalie in anomalies)


def test_taux_sans_compte() -> None:
    anomalies = tva.anomalies_ventilation(
        100.0,
        8.5,
        [{"taux": 8.5, "base_ht": 100.0, "montant_tva": 8.5}],
    )
    assert any("sans compte comptable" in anomalie for anomalie in anomalies)


def test_taux_sans_compte_ventilation() -> None:
    assert tva.taux_sans_compte([{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}]) == []
    assert tva.taux_sans_compte([{"taux": 0.0, "base_ht": 100.0, "montant_tva": 0.0}]) == []
    assert (
        tva.taux_sans_compte(
            [
                {"taux": 20.0, "base_ht": 50.0, "montant_tva": 10.0},
                {"taux": 8.5, "base_ht": 50.0, "montant_tva": 4.25},
                {"taux": 7.0, "base_ht": 10.0, "montant_tva": 0.7},
                {"taux": 8.5, "base_ht": 10.0, "montant_tva": 4.25},
            ]
        )
        == [7.0, 8.5]
    )
    # Une ligne a 0 EUR de TVA ne bloque pas l'export.
    assert (
        tva.taux_sans_compte([{"taux": 8.5, "base_ht": 100.0, "montant_tva": 0.0}])
        == []
    )


def test_factures_taux_sans_compte() -> None:
    valide = SimpleNamespace(
        id=1, ventilation=[{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}]
    )
    exoneree = SimpleNamespace(
        id=2, ventilation=[{"taux": 0.0, "base_ht": 100.0, "montant_tva": 0.0}]
    )
    invalide = SimpleNamespace(
        id=3, ventilation=[{"taux": 8.5, "base_ht": 100.0, "montant_tva": 8.5}]
    )
    melangee = SimpleNamespace(
        id=4,
        ventilation=[
            {"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0},
            {"taux": 7.0, "base_ht": 10.0, "montant_tva": 0.7},
        ],
    )
    par_attribut = SimpleNamespace(
        id=5,
        ventilation_tva=[
            SimpleNamespace(taux=8.55, base_ht=100.0, montant_tva=8.55)
        ],
    )
    resultats = tva.factures_taux_sans_compte(
        [valide, exoneree, invalide, melangee, par_attribut]
    )
    assert [(facture.id, taux) for facture, taux in resultats] == [
        (3, [8.5]),
        (4, [7.0]),
        (5, [8.55]),
    ]


def test_exonere_valide() -> None:
    assert (
        tva.anomalies_ventilation(
            100.0,
            0.0,
            [{"taux": 0.0, "base_ht": 100.0, "montant_tva": 0.0}],
        )
        == []
    )


def test_montants_valides() -> None:
    assert tva.anomalies_montants(100.0, 20.0, 120.0) == []


def test_ttc_incoherent() -> None:
    anomalies = tva.anomalies_montants(100.0, 20.0, 130.0)
    assert any("Contrôle mathématique" in anomalie for anomalie in anomalies)


def test_ecart_de_ttc_de_un_centime_tolere() -> None:
    assert tva.anomalies_montants(100.0, 20.0, 120.01) == []


def test_ecart_de_ttc_de_trois_centimes_refuse() -> None:
    anomalies = tva.anomalies_montants(100.0, 20.0, 120.03)
    assert any("Contrôle mathématique" in anomalie for anomalie in anomalies)


def test_montant_negatif() -> None:
    anomalies = tva.anomalies_montants(-100.0, 20.0, -80.0)
    assert any("négatif" in anomalie for anomalie in anomalies)


def test_montant_trop_grand() -> None:
    anomalies = tva.anomalies_montants(20_000_000.0, 4_000_000.0, 24_000_000.0)
    assert any("supérieur" in anomalie for anomalie in anomalies)


@pytest.mark.parametrize(
    ("ht", "tva_total", "ttc", "attendu"),
    [
        (float("nan"), 20.0, 120.0, "Montant HT illisible"),
        (100.0, float("nan"), 120.0, "TVA illisible"),
        (100.0, 20.0, float("nan"), "Montant TTC illisible"),
    ],
)
def test_anomalies_facture_refuse_un_montant_non_fini(
    ht: float, tva_total: float, ttc: float, attendu: str
) -> None:
    anomalies = tva.anomalies_facture(
        ht,
        tva_total,
        ttc,
        [{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}],
    )
    assert any(attendu in anomalie for anomalie in anomalies)


def test_verifier_facture_leve_une_erreur() -> None:
    with pytest.raises(ValueError, match="Contrôle mathématique"):
        tva.verifier_facture(
            100.0,
            20.0,
            130.0,
            [{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}],
        )


def test_verifier_montants_leve_une_erreur() -> None:
    with pytest.raises(ValueError, match="Contrôle mathématique"):
        tva.verifier_montants(100.0, 20.0, 130.0)


def test_verifier_ventilation_leve_une_erreur() -> None:
    with pytest.raises(ValueError, match="somme des bases"):
        tva.verifier_ventilation(
            100.0,
            16.0,
            [
                {"taux": 20.0, "base_ht": 40.0, "montant_tva": 8.0},
                {"taux": 20.0, "base_ht": 40.0, "montant_tva": 8.0},
            ],
        )


def test_ecart_d_un_centime_sur_la_base() -> None:
    anomalies = tva.anomalies_ventilation(
        100.01,
        20.0,
        [{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}],
    )
    assert any("somme des bases" in anomalie for anomalie in anomalies)


def test_ecart_d_un_centime_sur_base_taux() -> None:
    anomalies = tva.anomalies_ventilation(
        100.0,
        20.01,
        [{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.01}],
    )
    assert any("Ventilation TVA 1 incohérente" in anomalie for anomalie in anomalies)


def test_ligne_negative_ne_produit_pas_de_faux_total() -> None:
    anomalies = tva.anomalies_ventilation(
        100.0,
        20.0,
        [{"taux": 20.0, "base_ht": -1.0, "montant_tva": 20.0}],
    )
    assert any("négative" in anomalie for anomalie in anomalies)
    assert not any("détail =" in anomalie for anomalie in anomalies)


def test_tva_non_finie() -> None:
    anomalies = tva.anomalies_montants(100.0, float("nan"), 100.0)
    assert any("TVA illisible" in anomalie for anomalie in anomalies)


def test_ligne_illisible() -> None:
    anomalies = tva.anomalies_ventilation(
        100.0,
        20.0,
        [{"taux": 20.0, "base_ht": float("nan"), "montant_tva": 20.0}],
    )
    assert any("illisible" in anomalie for anomalie in anomalies)


def test_cumuler_par_taux_ignore_les_valeurs_invalides() -> None:
    cumul = tva.cumuler_par_taux(
        [
            {"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0},
            {"taux": 20.0, "base_ht": 50.0, "montant_tva": 10.0},
            {"taux": 10.0, "base_ht": float("nan"), "montant_tva": 1.0},
        ]
    )
    assert cumul == {20.0: (150.0, 30.0)}


def test_detail_tva_reel_et_repli() -> None:
    assert tva.detail_tva_reel([]) is False
    assert (
        tva.detail_tva_reel(
            [{"taux": 0.0, "base_ht": 100.0, "montant_tva": 20.0}]
        )
        is False
    )
    assert (
        tva.detail_tva_reel(
            [{"taux": 20.0, "base_ht": 100.0, "montant_tva": 20.0}]
        )
        is True
    )
    assert (
        tva.detail_tva_reel(
            [{"taux": 0.0, "base_ht": 100.0, "montant_tva": 0.0}]
        )
        is True
    )
