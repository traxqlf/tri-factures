"""Corriger ou annuler une facture deja enregistree.

Deux operations, utilisables depuis la fenetre « Mes factures » :

- **corriger** : changer le fournisseur, le numero, la date, le montant ou le
  type (facture / avoir) d'une ligne deja enregistree. Le PDF est renomme et
  range au nouveau nom, puis la base est mise a jour ;
- **annuler** : retirer completement une facture (erreur de saisie, doublon
  garde par erreur). Le PDF est deplace dans `factures_annulees/` avant la
  suppression de la ligne, jamais supprime.

Dans les deux cas, la base reste la seule source de verite : les deux classeurs
Excel, les ecritures FEC/CSV et le dossier du comptable sont regeneres a partir
d'elle, exactement comme a la fin d'un tri.
"""

from __future__ import annotations

import logging
import shutil
from datetime import date, datetime
from pathlib import Path
from typing import Any, cast

from src import excel_manager, export_comptable, fichiers
from src.config import Chemins
from src.database import BaseFactures, DoublonDetecte, FactureEnBase
from src.normalisation import (
    cle_numero,
    identite_fournisseur,
    meme_entite,
    normaliser_fournisseur,
)
from src.tva import (
    COMPTES_TVA,
    TAUX_TVA_PLAUSIBLES,
    anomalies_facture,
    compte_tva,
    taux_sans_compte,
)

logger = logging.getLogger(__name__)

TYPES_ACCEPTES = {"FACTURE", "AVOIR"}


# ---------------------------------------------------------------------------
# Lecture tolerante des saisies
# ---------------------------------------------------------------------------
def lire_montant(valeur: Any) -> float | None:
    """« 1 234,56 € » ou « 1234.56 » donnent 1234.56 ; None si illisible."""
    texte = str(valeur if valeur is not None else "").strip()
    texte = texte.replace("\u00a0", "").replace("\u202f", "").replace(" ", "")
    texte = texte.replace("€", "").replace(",", ".")
    if not texte:
        return None
    try:
        montant = float(texte)
    except ValueError:
        return None
    if montant <= 0 or montant > 10_000_000:
        return None
    return round(montant, 2)


def _limite_future() -> date:
    """Une date de facture ne peut pas etre loin dans l'avenir.

    La borne est calculee sans `replace(year=...)` : un 29 fevrier, cette
    ecriture levait une erreur et la correction devenait impossible.
    """
    aujourd = date.today()
    try:
        return aujourd.replace(year=aujourd.year + 1)
    except ValueError:
        return date(aujourd.year + 1, 2, 28)


def lire_date(valeur: Any) -> str | None:
    """Accepte le 05/11/2026 comme le 2026-11-05, rend toujours AAAA-MM-JJ."""
    texte = str(valeur or "").strip()
    for forme in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            moment = datetime.strptime(texte, forme)
        except ValueError:
            continue
        if moment.date() > _limite_future():
            return None
        return moment.strftime("%Y-%m-%d")
    return None


def lire_date_echeance(valeur: Any) -> str | None:
    """Date d'echeance facultative : vide reste vide, une date illisible donne None.

    Une echeance peut etre loin dans l'avenir : contrairement a la date de
    facture, aucune borne a un an ne s'applique.
    """
    texte = str(valeur or "").strip()
    if not texte:
        return ""
    for forme in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(texte, forme).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def lire_date_paiement(valeur: Any) -> str | None:
    """Date de paiement facultative, jamais dans l'avenir ; vide reste vide."""
    if not str(valeur or "").strip():
        return ""
    jour = lire_date(valeur)
    if jour is None or jour > date.today().isoformat():
        return None
    return jour


def _texte_propre(valeur: Any, maximum: int = 80) -> str:
    return " ".join(str(valeur or "").split())[:maximum]


def lire_taux_tva(valeur: Any) -> float | None:
    """« 20 », « 5,5 % » -> taux avec compte comptable ; None si vide ou inconnu."""
    texte = str(valeur if valeur is not None else "").strip()
    texte = texte.replace("%", "").replace(",", ".").strip()
    if not texte:
        return None
    try:
        taux = float(texte)
    except ValueError:
        return None
    for connu in COMPTES_TVA:
        if abs(connu - taux) <= 0.01:
            return connu
    return None


def _essai_montants(
    taux: list[float], bases: list[int], total_ttc: float
) -> tuple[float, float, list[dict[str, Any]]] | None:
    """Construit une facture candidate (bases en centimes) et la valide."""
    if any(base < 0 for base in bases):
        return None
    lignes = []
    for taux_ligne, base_centimes in zip(taux, bases):
        base = round(base_centimes / 100.0, 2)
        lignes.append(
            {
                "taux": taux_ligne,
                "base_ht": base,
                "montant_tva": round(base * taux_ligne / 100.0, 2),
            }
        )
    ht = round(sum(ligne["base_ht"] for ligne in lignes), 2)
    tva = round(sum(ligne["montant_tva"] for ligne in lignes), 2)
    if anomalies_facture(ht, tva, total_ttc, lignes):
        return None
    return ht, tva, lignes


def _ecarts_en_centimes(fenetre: int) -> list[int]:
    """Ecarts a essayer autour d'une base : 0, -1, +1, -2, +2..."""
    return [0] + [
        ecart for pas in range(1, fenetre + 1) for ecart in (-pas, pas)
    ]


def _repartitions_centimes(total: int, poids: list[float]) -> list[list[int]]:
    """Repartit un total de centimes, avec quelques variantes de arrondi."""
    nombre = len(poids)
    if nombre == 0:
        return []
    if nombre == 1:
        return [[total]]

    total_poids = sum(poids)
    if total_poids > 0:
        parts = [round(total * poids_i / total_poids) for poids_i in poids]
    else:
        parts = [total // nombre for _ in poids]
    parts[-1] += total - sum(parts)
    variantes = [parts]

    egales = [total // nombre for _ in poids]
    egales[-1] += total - sum(egales)
    if egales != parts:
        variantes.append(egales)

    for index in range(nombre):
        source = nombre - 1 if index != nombre - 1 else 0
        if source == index:
            continue
        for delta in (-1, 1):
            variante = list(parts)
            if variante[source] - delta < 0 or variante[index] + delta < 0:
                continue
            variante[source] -= delta
            variante[index] += delta
            if variante not in variantes:
                variantes.append(variante)
    return variantes


def _nouveaux_montants(
    facture: FactureEnBase,
    total_ttc: float,
    taux_impose: float | None = None,
) -> tuple[float, float, list[dict[str, Any]]]:
    """Recalcule HT, TVA et ventilation pour un nouveau total TTC.

    Le resultat est toujours accepte par le controle TVA partage : une
    correction ne peut pas enregistrer une facture que l'export refuserait.
    La TVA de chaque ligne est calculee depuis sa base ; quelques centimes de
    base (10 au plus) sont deplaces pour retrouver le total TTC. Une somme
    exactement egale au TTC est preferee ; a defaut, l'ecart de 0,02 € admis
    par le controle des montants est utilise.

    Avec `taux_impose`, seules les lignes dont le taux n'a pas de compte
    comptable sont recalculees avec ce taux ; les lignes valides gardent leur
    base et leur TVA. Sans lui, les taux de la facture sont conserves.
    Leve ValueError si aucun decoupage valide n'existe (taux sans compte...).
    """
    total_ttc = round(total_ttc, 2)
    lignes_source = list(facture.ventilation or [])
    remplaces: list[int] = []
    bases_fixes: list[int] = []
    if taux_impose is not None:
        if compte_tva(taux_impose) is None:
            raise ValueError(
                f"Le taux de TVA de {taux_impose:g} % n'a pas de compte comptable."
            )
        if not lignes_source:
            taux = [round(float(taux_impose), 2)]
            bases_source = [facture.montant_ht]
        else:
            taux_source = [
                round(float(ligne.get("taux", 0.0) or 0.0), 2)
                for ligne in lignes_source
            ]
            bases_source = [
                float(ligne.get("base_ht", 0.0) or 0.0)
                for ligne in lignes_source
            ]
            montants_source = [
                float(ligne.get("montant_tva", 0.0) or 0.0)
                for ligne in lignes_source
            ]
            remplaces = [
                index
                for index, (taux_ligne, montant_ligne) in enumerate(
                    zip(taux_source, montants_source)
                )
                if compte_tva(taux_ligne) is None
                and (abs(taux_ligne) > 0.01 or montant_ligne > 0)
            ]
            if not remplaces:
                raise ValueError(
                    "Cette facture n'a pas de taux de TVA sans compte comptable "
                    "à corriger."
                )
            taux = [
                round(float(taux_impose), 2) if index in remplaces else taux_ligne
                for index, taux_ligne in enumerate(taux_source)
            ]
            bases_fixes = [
                round(base * 100) if index not in remplaces else 0
                for index, base in enumerate(bases_source)
            ]
    elif lignes_source:
        taux = [
            round(float(ligne.get("taux", 0.0) or 0.0), 2)
            for ligne in lignes_source
        ]
        bases_source = [
            float(ligne.get("base_ht", 0.0) or 0.0) for ligne in lignes_source
        ]
    else:
        # Facture sans detail de TVA : on reprend le taux moyen d'origine.
        if facture.montant_ht:
            taux = [
                round(facture.montant_tva_total / facture.montant_ht * 100, 2)
            ]
            bases_source = [facture.montant_ht]
        else:
            taux = [0.0]
            bases_source = [0.0]

    for taux_ligne in taux:
        if not any(
            abs(taux_ligne - plausible) <= 0.01
            for plausible in TAUX_TVA_PLAUSIBLES
        ):
            raise ValueError(
                f"Le taux de TVA de {taux_ligne:g} % n'est pas reconnu."
            )
        if abs(taux_ligne) > 0.01 and compte_tva(taux_ligne) is None:
            raise ValueError(
                f"Le taux de TVA de {taux_ligne:g} % n'a pas de compte comptable."
            )

    candidats: list[tuple[int, ...]] = []
    if taux_impose is not None and lignes_source:
        base_fixe = sum(bases_fixes)
        tva_fixe = sum(
            round(bases_fixes[index] / 100.0 * taux[index] / 100.0, 2)
            for index in range(len(taux))
            if index not in remplaces
        )
        reste = round(total_ttc - base_fixe / 100.0 - tva_fixe, 2)
        cible = round(reste * 100 / (1 + taux_impose / 100))
        poids = [max(0.0, bases_source[index]) for index in remplaces]
        for total_base in (cible + ecart for ecart in _ecarts_en_centimes(10)):
            if total_base < 0:
                continue
            for repartition in _repartitions_centimes(total_base, poids):
                bases = list(bases_fixes)
                for index, centimes in zip(remplaces, repartition):
                    bases[index] = centimes
                candidats.append(tuple(bases))
    elif len(taux) == 1:
        centre = round(total_ttc * 100 / (1 + taux[0] / 100))
        candidats = [
            (centre + ecart,) for ecart in _ecarts_en_centimes(5)
        ]
    else:
        ancien = sum(
            base * (1 + taux_ligne / 100)
            for base, taux_ligne in zip(bases_source, taux)
        )
        proportion = total_ttc / ancien if ancien else 1.0
        initiales = [
            max(0, round(base * proportion * 100)) for base in bases_source
        ]
        for index in [len(taux) - 1, *range(len(taux) - 1)]:
            for ecart in _ecarts_en_centimes(10):
                bases = list(initiales)
                bases[index] += ecart
                candidats.append(tuple(bases))

    secours: tuple[float, float, list[dict[str, Any]]] | None = None
    for candidat in candidats:
        resultat = _essai_montants(taux, list(candidat), total_ttc)
        if resultat is None:
            continue
        ht, tva_total, _lignes = resultat
        if round(ht + tva_total, 2) == total_ttc:
            return resultat
        if secours is None:
            secours = resultat
    if secours is not None:
        return secours
    if taux_impose is not None:
        raise ValueError(
            f"Le total TTC de {total_ttc:.2f} € ne peut pas être réparti "
            f"avec le taux de TVA de {taux_impose:g} %."
        )
    raise ValueError(
        f"Le total TTC de {total_ttc:.2f} € ne peut pas être réparti "
        "exactement avec les taux de TVA de cette facture."
    )


# ---------------------------------------------------------------------------
# Mise a jour des exports
# ---------------------------------------------------------------------------
def rafraichir_exports(base: BaseFactures, chemins: Chemins) -> list[str]:
    """Reecrit les tableaux et le dossier comptable. Ne bloque jamais.

    Returns:
        Les avertissements a montrer a l'utilisateur, sans masquer l'erreur.
    """
    avertissements: list[str] = []
    try:
        excel_manager.synchroniser(base, chemins.suivi_xlsx, chemins.tva_xlsx)
    except Exception as exc:
        logger.exception("Tableaux Excel impossibles a mettre a jour")
        avertissements.append(
            "Les tableaux Excel n'ont pas pu être mis à jour. "
            "Fermez-les puis relancez le tri."
        )
        logger.debug("Detail Excel : %s", exc)
    try:
        resultat = export_comptable.preparer(base, chemins)
        avertissements.extend(
            str(a)
            for a in cast(list[object], resultat.get("avertissements", []))
        )
    except Exception as exc:
        logger.exception("Dossier comptable impossible a mettre a jour")
        avertissements.append(
            "Le dossier du comptable n'a pas pu être entièrement mis à jour."
        )
        logger.debug("Detail comptable : %s", exc)
    return avertissements


def _dossier_annulees(chemins: Chemins) -> Path:
    """Les PDF annules restent a cote du dossier de rangement, jamais effaces."""
    return Path(chemins.archives).parent / "factures_annulees"


def _deplacer_archive(
    chemins: Chemins,
    base: BaseFactures,
    facture: FactureEnBase,
    fournisseur_normalise: str,
    date_facture: str,
    numero_facture: str,
) -> tuple[str, list[str]]:
    """Renomme le PDF selon la correction. Retourne (nouveau chemin, alertes)."""
    if not facture.fichier_archive:
        return "", []
    source = fichiers.resoudre_archive(facture.fichier_archive, chemins.archives)
    if source is None or not source.is_file():
        return facture.fichier_archive, [
            "Le PDF de cette facture est introuvable ; son chemin n'a pas été changé."
        ]

    dossier = Path(chemins.archives) / fichiers.slug_court(
        fournisseur_normalise, fichiers.LONGUEUR_DOSSIER_FOURNISSEUR
    )
    try:
        dossier.mkdir(parents=True, exist_ok=True)
        destination = fichiers.chemin_libre(
            dossier, fichiers.nom_archive(date_facture, fournisseur_normalise, numero_facture)
        )
        if source.resolve() == destination.resolve():
            return str(source.resolve()), []
        shutil.move(str(source), str(destination))
    except OSError as exc:
        logger.exception("PDF non renomme apres correction")
        return facture.fichier_archive, [
            f"Le PDF n'a pas pu être renommé : {exc}. La facture est corrigée, "
            "mais son fichier garde l'ancien nom."
        ]

    nouveau = str(destination.resolve())
    try:
        base.definir_archive(facture.id, nouveau)
    except Exception:
        logger.exception("Chemin du PDF non enregistre apres correction")
        try:
            shutil.move(nouveau, str(source))
        except OSError:
            logger.exception("PDF non remis a son ancien emplacement")
        return facture.fichier_archive, [
            "Le nouveau chemin du PDF n'a pas pu être enregistré. "
            "Le fichier a été remis à son ancien emplacement."
        ]
    return nouveau, []


# ---------------------------------------------------------------------------
# Corriger
# ---------------------------------------------------------------------------
def modifier(
    chemins: Chemins,
    identifiant: int,
    fournisseur: Any,
    numero: Any,
    date_facture: Any,
    montant_ttc: Any,
    type_document: Any = "FACTURE",
    taux_tva: Any = "",
    date_echeance: Any = None,
    date_paiement: Any = None,
) -> tuple[bool, str]:
    """Corrige une facture deja enregistree. Retourne (reussi, message).

    `taux_tva` est facultatif. Quand il est fourni, il doit designer un taux
    avec compte comptable : les lignes dont le taux n'a pas de compte sont
    recalculees avec ce taux, sans changer le montant TTC. Les lignes valides
    gardent leur base et leur TVA. Cela permet de debloquer une facture
    signalee sans l'annuler.

    `date_echeance` et `date_paiement` sont facultatifs : None conserve la
    valeur enregistree, une chaine vide efface la date. Un avoir n'a ni
    echeance ni date de paiement.
    """
    base = BaseFactures(chemins.base_db)
    facture = base.obtenir(int(identifiant))
    if facture is None:
        return False, "Cette facture n'est plus dans la liste. Fermez la fenêtre et rouvrez-la."

    nom = _texte_propre(fournisseur, 120)
    if not nom:
        return False, "Tapez le nom du fournisseur."

    numero_propre = _texte_propre(numero, 60)
    if not numero_propre:
        return False, "Tapez le numéro de la facture."

    jour = lire_date(date_facture)
    if jour is None:
        return False, "La date n'est pas correcte. Utilisez le calendrier, ou le format 05/11/2026."

    total = lire_montant(montant_ttc)
    if total is None:
        return False, "Le montant total n'est pas correct. Tapez par exemple 1 234,56."

    type_propre = str(type_document or "FACTURE").strip().upper()
    if type_propre not in TYPES_ACCEPTES:
        type_propre = "FACTURE"

    taux_impose: float | None = None
    if str(taux_tva if taux_tva is not None else "").strip():
        taux_impose = lire_taux_tva(taux_tva)
        if taux_impose is None:
            choix = ", ".join(
                f"{taux:g} %".replace(".", ",")
                for taux in sorted(COMPTES_TVA, reverse=True)
            )
            return False, (
                "Choisissez un taux de TVA avec compte comptable : "
                f"{choix}."
            )
        if not taux_sans_compte(facture.ventilation):
            return False, (
                "Cette facture n'a pas de taux de TVA sans compte comptable "
                "à corriger."
            )

    normalise = normaliser_fournisseur(nom)
    cle_nouvelle = cle_numero(numero_propre)
    autres = base.toutes_les_factures()
    for autre in autres:
        if autre.id == facture.id or cle_numero(autre.numero_facture) != cle_nouvelle:
            continue
        if str(autre.type or "").strip().upper() != type_propre:
            continue
        if meme_entite(autre.fournisseur_brut or autre.fournisseur, nom):
            return False, (
                f"Une autre facture n° {numero_propre} existe déjà pour {autre.fournisseur}. "
                "Vérifiez le numéro, ou annulez l'autre facture d'abord."
            )

    # Deux entites differentes (ACME SAS / ACME SARL) peuvent porter le meme
    # numero : dans ce cas, la ligne corrigee garde sa propre cle de stockage.
    cle_stockage = normalise
    for autre in autres:
        if autre.id == facture.id or cle_numero(autre.numero_facture) != cle_nouvelle:
            continue
        if str(autre.type or "").strip().upper() != type_propre:
            continue
        if not meme_entite(autre.fournisseur_brut or autre.fournisseur, nom):
            cle_stockage = identite_fournisseur(nom)
            break

    nouvelle_echeance: str | None = None
    nouveau_paiement: str | None = None
    if type_propre != "AVOIR":
        if date_echeance is not None:
            echeance_lue = lire_date_echeance(date_echeance)
            if echeance_lue is None:
                return False, (
                    "La date d'échéance n'est pas correcte. "
                    "Utilisez le calendrier, ou le format 05/11/2026."
                )
            nouvelle_echeance = echeance_lue
        if date_paiement is not None:
            paiement_lu = lire_date_paiement(date_paiement)
            if paiement_lu is None:
                return False, (
                    "La date de paiement n'est pas correcte. "
                    "Choisissez une date jusqu'à aujourd'hui."
                )
            nouveau_paiement = paiement_lu

    montants_actuels_valides = (
        taux_impose is None
        and abs(total - facture.montant_ttc) < 0.005
        and not anomalies_facture(
            facture.montant_ht,
            facture.montant_tva_total,
            facture.montant_ttc,
            facture.ventilation or [],
        )
    )
    if montants_actuels_valides:
        ht = facture.montant_ht
        tva = facture.montant_tva_total
        ventilation = [dict(ligne) for ligne in (facture.ventilation or [])]
    else:
        try:
            ht, tva, ventilation = _nouveaux_montants(facture, total, taux_impose)
        except ValueError as exc:
            return False, f"La correction n'a pas été enregistrée. {exc}"
    try:
        base.mettre_a_jour(
            facture.id,
            fournisseur=nom,
            fournisseur_normalise=cle_stockage,
            numero_facture=numero_propre,
            date_facture=jour,
            type_facture=type_propre,
            montant_ht=ht,
            montant_tva_total=tva,
            montant_ttc=total,
            ventilation=ventilation,
            date_echeance=nouvelle_echeance,
            date_paiement=nouveau_paiement,
        )
    except DoublonDetecte:
        return False, (
            "Une autre facture porte déjà ce numéro pour ce fournisseur. "
            "Corrigez le numéro, ou annulez d'abord l'autre facture."
        )
    except Exception:
        logger.exception("Correction impossible de la facture %s", facture.id)
        return False, "La correction n'a pas pu être enregistrée. Réessayez dans un instant."

    avertissements: list[str] = []
    nouveau_chemin, alertes_pdf = _deplacer_archive(
        chemins, base, facture, normalise, jour, numero_propre
    )
    avertissements.extend(alertes_pdf)
    if nouveau_chemin != facture.fichier_archive:
        _retirer_copie_comptable(chemins, facture)
    avertissements.extend(rafraichir_exports(base, chemins))
    logger.info(
        "Facture %s corrigee : %s n° %s du %s, %.2f EUR",
        facture.id,
        nom,
        numero_propre,
        jour,
        total,
    )
    if taux_impose is None:
        message = "La facture est corrigée. Les tableaux et le dossier du comptable sont à jour."
    else:
        taux_texte = f"{taux_impose:g} %".replace(".", ",")
        message = (
            f"La facture est corrigée avec le taux de TVA de {taux_texte}. "
            "Les tableaux et le dossier du comptable sont à jour."
        )
    if avertissements:
        message += " Points à vérifier : " + " ".join(avertissements)
    return True, message


def modifier_paiement(
    chemins: Chemins,
    identifiant: int,
    date_echeance: Any = "",
    date_paiement: Any = "",
) -> tuple[bool, str]:
    """Met a jour l'echeance et la date de paiement d'une facture."""
    base = BaseFactures(chemins.base_db)
    facture = base.obtenir(int(identifiant))
    if facture is None:
        return False, "Cette facture n'est plus dans la liste. Fermez la fenêtre et rouvrez-la."
    if str(facture.type or "").strip().upper() == "AVOIR":
        return False, "Un avoir n'a pas de suivi de paiement."

    echeance = lire_date_echeance(date_echeance)
    if echeance is None:
        return False, (
            "La date d'échéance n'est pas correcte. "
            "Utilisez le calendrier, ou le format 05/11/2026."
        )
    paiement = lire_date_paiement(date_paiement)
    if paiement is None:
        return False, (
            "La date de paiement n'est pas correcte. "
            "Choisissez une date jusqu'à aujourd'hui."
        )
    try:
        base.mettre_a_jour_paiement(
            facture.id, date_echeance=echeance, date_paiement=paiement
        )
    except Exception:
        logger.exception("Paiement non enregistre pour la facture %s", facture.id)
        return False, "Le paiement n'a pas pu être enregistré. Réessayez dans un instant."

    numero = facture.numero_facture or "sans numéro"
    if paiement:
        jour = datetime.strptime(paiement, "%Y-%m-%d").strftime("%d/%m/%Y")
        message = f"Facture n° {numero} marquée payée le {jour}."
    else:
        message = f"Facture n° {numero} marquée à payer."
    logger.info(
        "Paiement de la facture %s mis a jour : echeance=%s paiement=%s",
        facture.id,
        echeance,
        paiement,
    )
    return True, message


# ---------------------------------------------------------------------------
# Annuler
# ---------------------------------------------------------------------------

def _ranger_pdf_annule(
    chemins: Chemins, facture: FactureEnBase
) -> tuple[str, Path | None, Path | None, bool]:
    """Deplace le PDF dans factures_annulees/.

    Returns:
        (message, source, destination, reussi). `reussi` vaut False si le PDF
        existe mais n'a pas pu etre deplace : la ligne ne doit alors pas etre
        supprimee.
    """
    if not facture.fichier_archive:
        return "", None, None, True
    archives = Path(chemins.archives).resolve()
    source = fichiers.resoudre_archive(facture.fichier_archive, archives)
    if source is None or not source.is_file():
        return "", None, None, True

    try:
        relatif = source.resolve().relative_to(archives)
    except (OSError, ValueError):
        relatif = Path(source.name)

    try:
        cible_dossier = _dossier_annulees(chemins) / relatif.parent
        cible_dossier.mkdir(parents=True, exist_ok=True)
        cible = fichiers.chemin_libre(cible_dossier, source.name)
        shutil.move(str(source), str(cible))
    except OSError as exc:
        logger.warning("PDF non deplacable vers factures_annulees (%s) : %s", source, exc)
        return (
            " Le PDF n'a pas pu être déplacé ; la facture est conservée.",
            None,
            None,
            False,
        )
    return (
        f" Le PDF a été déplacé dans « {_dossier_annulees(chemins).name} ».",
        source,
        cible,
        True,
    )


def _retirer_copie_comptable(chemins: Chemins, facture: FactureEnBase) -> None:
    """Supprime la copie du PDF deja deposee dans le dossier du comptable."""
    if not facture.fichier_archive:
        return
    racine = Path(chemins.comptable) / "factures"
    if not racine.is_dir():
        return
    nom = Path(facture.fichier_archive).name
    for candidat in racine.rglob(nom):
        try:
            candidat.unlink()
        except OSError:
            logger.debug("Copie comptable non supprimable : %s", candidat)


def annuler(chemins: Chemins, identifiant: int) -> tuple[bool, str]:
    """Retire definitivement une facture des tableaux. Retourne (reussi, message)."""
    base = BaseFactures(chemins.base_db)
    facture = base.obtenir(int(identifiant))
    if facture is None:
        return False, "Cette facture n'est plus dans la liste. Fermez la fenêtre et rouvrez-la."

    message_pdf, source_pdf, destination_pdf, pdf_deplace = _ranger_pdf_annule(
        chemins, facture
    )
    if not pdf_deplace:
        return False, (
            "La facture n'a pas été retirée : son PDF n'a pas pu être déplacé. "
            "Vérifiez le dossier « factures_annulees », puis réessayez."
        )
    try:
        supprimee = base.supprimer(facture.id)
    except Exception:
        logger.exception("Annulation impossible de la facture %s", facture.id)
        if source_pdf and destination_pdf and destination_pdf.exists():
            try:
                shutil.move(str(destination_pdf), str(source_pdf))
            except OSError:
                logger.exception("PDF non remis apres echec de l'annulation")
        return False, "La facture n'a pas pu être annulée. Réessayez dans un instant."
    if not supprimee:
        if source_pdf and destination_pdf and destination_pdf.exists():
            try:
                shutil.move(str(destination_pdf), str(source_pdf))
            except OSError:
                logger.exception("PDF non remis apres facture introuvable")
        return False, "Cette facture n'est plus dans la liste."

    _retirer_copie_comptable(chemins, facture)
    avertissements = rafraichir_exports(base, chemins)
    logger.info(
        "Facture %s annulee : %s n° %s du %s, %.2f EUR",
        facture.id,
        facture.fournisseur,
        facture.numero_facture,
        facture.date_facture,
        facture.montant_ttc,
    )
    message = (
        f"La facture n° {facture.numero_facture} de {facture.fournisseur} a été retirée "
        f"des tableaux.{message_pdf}"
    )
    if avertissements:
        message += " Points à vérifier : " + " ".join(avertissements)
    return True, message
