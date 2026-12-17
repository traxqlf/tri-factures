"""Extraction des donnees d'une facture PDF.

Deux chemins, dans cet ordre :

1. **Factur-X** (factures electroniques Agiris, exports ZUGFeRD) : le XML
   embarque dans le PDF est lu avec `pypdf` (+ `factur-x` si disponible) et
   fournit 100 % des champs sans aucun appel reseau. Deterministe, 0 erreur.
2. **Gemini** : si aucun XML exploitable n'est trouve, le PDF brut est envoye a
   l'API Google Gemini avec un schema Pydantic strict, `temperature=0.0`,
   une courte pause entre deux appels (palier gratuit), un retry automatique
   sur erreur 429/503 (avec passage a un autre modele si celui-ci est sature
   ou retire par Google) et une reflexion interne desactivee
   (`thinking_budget=0`) pour ne pas payer de tokens de raisonnement.
"""

from __future__ import annotations

import base64
import json
import logging
import math
import os
import re
import threading
import time
import unicodedata
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

from pydantic import BaseModel, Field, field_validator, model_validator

from src.config import (
    PAUSE_API_SECONDES,
    charger_env,
    get_gemini_api_key,
    get_gemini_model,
)
from src.identite import (
    nettoyer_destinataire,
    normaliser_iban,
    normaliser_siren,
    normaliser_tva,
)
from src.normalisation import normaliser_devise

logger = logging.getLogger(__name__)

#: Delai maximal d'une reponse Gemini (secondes). Une requete bloquee ne doit
#: pas immobiliser le tri : l'utilisateur voit une erreur claire et reessaie.
DELAI_GEMINI_SECONDES = 60

#: Dernier message d'erreur lisible, pour l'afficher dans l'interface.
_derniere_erreur = ""


def derniere_erreur() -> str:
    """Dernier echec d'extraction, en francais et sans detail technique."""
    return _derniere_erreur


def _noter_erreur(message: str) -> None:
    global _derniere_erreur
    _derniere_erreur = message


# ---------------------------------------------------------------------------
# Schema de donnees
# ---------------------------------------------------------------------------
class LigneTVA(BaseModel):
    """Une ligne de ventilation de TVA (un taux)."""

    taux: float = Field(description="Taux de TVA en pourcentage, ex. 20.0, 10.0, 5.5, 0.0")
    base_ht: float = Field(description="Base HT soumise a ce taux, dans la devise de la facture")
    montant_tva: float = Field(description="Montant de TVA pour ce taux, dans la devise de la facture")

    @field_validator("taux", "base_ht", "montant_tva", mode="before")
    @classmethod
    def _montant_fini(cls, valeur: Any) -> float:
        """Refuse les valeurs impossibles (NaN, infini) renvoyees par l'IA."""
        return _vers_float(valeur)


#: Types de document reconnus. Seuls "facture" et "avoir" sont comptabilises ;
#: "devis" et "bon_de_livraison" sont ecartes automatiquement.
TYPES_DOCUMENT = ("facture", "avoir", "devis", "bon_de_livraison", "autre")


class FactureExtraite(BaseModel):
    """Toutes les donnees utiles d'une facture ou d'un avoir."""

    type_document: str = Field(
        default="facture",
        description="Nature du document : facture, avoir, devis, bon_de_livraison ou autre",
    )
    fournisseur_brut: str = Field(description="Nom du fournisseur tel qu'il apparait sur la facture")
    numero_facture: str = Field(description="Numero de facture, sans prefixe de type")
    date_facture: str = Field(description="Date de la facture au format AAAA-MM-JJ")
    date_echeance: str = Field(
        default="",
        description=(
            "Date limite de paiement au format AAAA-MM-JJ, si le document en indique une ; "
            "chaine vide si absente"
        ),
    )
    montant_ht: float = Field(description="Montant total HT dans la devise de la facture")
    ventilation_tva: list[LigneTVA] = Field(
        default_factory=list,
        description="Une ligne par taux de TVA presente sur la facture",
    )
    montant_tva_total: float = Field(description="Montant total de TVA dans la devise de la facture")
    montant_ttc: float = Field(description="Montant total TTC dans la devise de la facture")
    est_un_avoir: bool = Field(description="Vrai si le document est un avoir / credit note")
    numero_facture_origine: str = Field(
        default="",
        description=(
            "Numero de la facture d'origine citee sur un avoir ; "
            "chaine vide pour une facture ou si absent"
        ),
    )
    devise: str = Field(
        default="EUR",
        description=(
            "Code ISO 4217 de la monnaie de la facture (EUR, USD, GBP, CHF...). "
            "Mets EUR si la facture est en euros ou si la monnaie n'est pas indiquee."
        ),
    )
    autoliquidation: bool = Field(
        default=False,
        description=(
            "Vrai uniquement si la facture indique que la TVA est due par le client "
            "(autoliquidation, reverse charge, TVA intracommunautaire due par "
            "l'acheteur). Faux si la facture applique une TVA normale ou mentionne "
            "seulement le numero de TVA intracommunautaire du fournisseur."
        ),
    )
    destinataire: str = Field(
        default="",
        description=(
            "Nom du client / destinataire (l'entreprise qui recoit la facture) "
            "tel qu'il figure sur le document, sans adresse ; vide si absent"
        ),
    )
    siren: str = Field(
        default="",
        description=(
            "SIREN (9 chiffres) ou SIRET du fournisseur ; vide si absent"
        ),
    )
    numero_tva: str = Field(
        default="",
        description=(
            "Numero de TVA intracommunautaire du fournisseur tel qu'imprime ; "
            "vide si absent"
        ),
    )
    iban: str = Field(
        default="",
        description=("IBAN du fournisseur (compte a crediter), sans espaces ; vide si absent"),
    )

    @field_validator("type_document", mode="before")
    @classmethod
    def _normaliser_type(cls, valeur: Any) -> str:
        """Ramene la reponse de l'IA a l'un des cinq types connus."""
        texte = str(valeur or "").strip().lower()
        texte = "".join(
            caractere
            for caractere in unicodedata.normalize("NFKD", texte)
            if not unicodedata.combining(caractere)
        )
        texte = re.sub(r"[^a-z]+", "_", texte).strip("_")
        if not texte:
            # Absent : on garde le comportement historique (document traite).
            return "facture"
        if (
            "proforma" in texte
            or "pro_forma" in texte
            or "devis" in texte
            or "quotation" in texte
            or "quote" in texte
        ):
            return "devis"
        if "livraison" in texte or texte in ("bl", "bon_de_livraison") or "delivery" in texte:
            return "bon_de_livraison"
        if "avoir" in texte or "credit" in texte:
            return "avoir"
        if "facture" in texte or "invoice" in texte:
            return "facture"
        return "autre"

    @field_validator("date_facture")
    @classmethod
    def _valider_date(cls, valeur: str) -> str:
        """Ramene la date au format ISO et rejette les dates impossibles."""
        normalisee = _normaliser_date(str(valeur or ""))
        if normalisee is None:
            raise ValueError(f"Date de facture illisible : {valeur!r}")
        return normalisee

    @field_validator("date_echeance", mode="before")
    @classmethod
    def _valider_echeance(cls, valeur: Any) -> str:
        """Garde une date d'echeance valide ; une valeur absente ou illisible donne vide."""
        texte = str(valeur if valeur is not None else "").strip()
        if not texte or texte.lower() in {"null", "none", "n.a.", "n/a", "na", "-"}:
            return ""
        return _normaliser_date(texte) or ""

    @field_validator(
        "fournisseur_brut", "numero_facture", "numero_facture_origine", mode="before"
    )
    @classmethod
    def _nettoyer_texte(cls, valeur: Any) -> str:
        return " ".join(str(valeur or "").split())

    @field_validator("devise", mode="before")
    @classmethod
    def _normaliser_devise(cls, valeur: Any) -> str:
        """Code devise en majuscules ; symboles et noms courants reconnus."""
        return normaliser_devise(valeur)

    @field_validator("destinataire", mode="before")
    @classmethod
    def _nettoyer_destinataire(cls, valeur: Any) -> str:
        return nettoyer_destinataire(valeur)

    @field_validator("siren", mode="before")
    @classmethod
    def _normaliser_siren(cls, valeur: Any) -> str:
        return normaliser_siren(valeur)

    @field_validator("numero_tva", mode="before")
    @classmethod
    def _normaliser_numero_tva(cls, valeur: Any) -> str:
        return normaliser_tva(valeur)

    @field_validator("iban", mode="before")
    @classmethod
    def _normaliser_iban(cls, valeur: Any) -> str:
        return normaliser_iban(valeur)

    @field_validator("montant_ht", "montant_tva_total", "montant_ttc", mode="before")
    @classmethod
    def _nettoyer_montant(cls, valeur: Any) -> float:
        return _vers_float(valeur)

    @model_validator(mode="after")
    def _coherence_avoir(self) -> "FactureExtraite":
        """Un avoir a toujours le type avoir et des montants positifs.

        Le signe negatif n'est applique qu'une seule fois, dans Excel, le FEC
        et le bilan. Cette normalisation evite qu'un avoir extrait avec des
        montants negatifs soit compte deux fois en negatif.
        """
        avoir = bool(self.est_un_avoir or self.type_document == "avoir")
        if avoir:
            self.type_document = "avoir"
            self.est_un_avoir = True
            self.montant_ht = abs(self.montant_ht)
            self.montant_tva_total = abs(self.montant_tva_total)
            self.montant_ttc = abs(self.montant_ttc)
            self.ventilation_tva = [
                LigneTVA(
                    taux=ligne.taux,
                    base_ht=abs(ligne.base_ht),
                    montant_tva=abs(ligne.montant_tva),
                )
                for ligne in self.ventilation_tva
            ]
        else:
            self.est_un_avoir = False
        return self


def _vers_float(valeur: Any) -> float:
    """Convertit '1 234,56 EUR' / '1.234,56' / 1234.56 en float.

    Un montant non fini (NaN, infini) est refuse : l'IA en produit parfois,
    et il faisait echouer silencieusement l'enregistrement en base et
    l'ecriture des tableaux Excel.
    """
    if isinstance(valeur, (int, float)) and not isinstance(valeur, bool):
        nombre = float(valeur)
    else:
        texte = str(valeur if valeur is not None else "").strip()
        if not texte:
            raise ValueError("Montant absent")
        texte = _nettoyer_nombre(texte)
        if "," in texte and "." in texte:
            if texte.rfind(",") > texte.rfind("."):
                texte = texte.replace(".", "").replace(",", ".")
            else:
                texte = texte.replace(",", "")
        elif "," in texte:
            texte = texte.replace(",", ".")
        nombre = float(texte)
    if not math.isfinite(nombre):
        raise ValueError(f"Montant invalide : {valeur!r}")
    return nombre


def _nettoyer_nombre(texte: str) -> str:
    """Retire espaces insecables, espaces fines et symboles monetaires."""
    for caractere in ("\u202f", "\xa0", " ", "\u2009"):
        texte = texte.replace(caractere, "")
    for symbole in ("€", "EUR", "eur"):
        texte = texte.replace(symbole, "")
    return texte.strip()


# ---------------------------------------------------------------------------
# Chemin 1 : PDF texte / XML Factur-X
# ---------------------------------------------------------------------------
def _local(balise: str) -> str:
    return balise.rsplit("}", 1)[-1]


def _enfants(element: ET.Element, nom: str) -> list[ET.Element]:
    return [enfant for enfant in list(element) if _local(enfant.tag) == nom]


def _descendants(element: ET.Element, nom: str) -> list[ET.Element]:
    return [noeud for noeud in element.iter() if _local(noeud.tag) == nom]


def _premier_texte(element: ET.Element | None, nom: str) -> str:
    if element is None:
        return ""
    for noeud in _descendants(element, nom):
        if noeud.text and noeud.text.strip():
            return noeud.text.strip()
    return ""


def lire_xml_facturx(chemin_pdf: Any) -> bytes | None:
    """Retourne le XML embarque (Factur-X / ZUGFeRD) ou None."""
    try:
        from pypdf import PdfReader
    except ImportError:  # pragma: no cover
        logger.warning("pypdf absent : impossible de lire un XML Factur-X.")
        return None

    try:
        lecteur = PdfReader(str(chemin_pdf))
    except Exception as exc:
        logger.warning("PDF illisible (%s) : %s", chemin_pdf, exc)
        return None

    # 1) Pieces jointes PDF (cas nominal Factur-X).
    try:
        for nom, contenus in (lecteur.attachments or {}).items():
            nom_minuscule = str(nom).lower()
            if "factur" in nom_minuscule or "zugferd" in nom_minuscule or nom_minuscule.endswith(".xml"):
                for contenu in contenus:
                    brut = contenu if isinstance(contenu, bytes) else bytes(contenu)
                    if b"<" in brut:
                        return brut
    except Exception as exc:  # pragma: no cover - defensive
        logger.debug("Lecture des pieces jointes impossible : %s", exc)

    # 2) Repli : XML Factur-X en flux brut dans le PDF.
    try:
        for page in lecteur.pages:
            contenu_page = page.get_contents()
            if contenu_page is None:
                continue
            brut_page = contenu_page.get_data()
            index = brut_page.find(b"<?xml")
            if index >= 0 and b"CrossIndustryInvoice" in brut_page:
                fin = brut_page.find(b"</rsm:CrossIndustryInvoice>", index)
                if fin > 0:
                    return brut_page[index : fin + len(b"</rsm:CrossIndustryInvoice>")]
    except Exception:  # pragma: no cover - defensive
        pass
    return None


def extraire_depuis_xml(brut_xml: bytes) -> FactureExtraite | None:
    """Analyse un XML Factur-X (CII) ou UBL et retourne une FactureExtraite."""
    try:
        racine = ET.fromstring(brut_xml)
    except ET.ParseError as exc:
        logger.warning("XML Factur-X illisible : %s", exc)
        return None

    est_cii = _local(racine.tag) == "CrossIndustryInvoice"
    est_ubl = _local(racine.tag) in ("Invoice", "CreditNote")
    if not est_cii and not est_ubl:
        logger.warning("XML non reconnu (racine %s).", _local(racine.tag))
        return None

    if est_cii:
        return _extraire_cii(racine)
    return _extraire_ubl(racine)


def _extraire_cii(racine: ET.Element) -> FactureExtraite | None:
    document = next(iter(_descendants(racine, "ExchangedDocument")), None)
    if document is None:
        return None

    numero = _premier_texte(document, "ID")
    code_type = _premier_texte(document, "TypeCode") or "380"
    date_brute = ""
    for noeud in _descendants(document, "DateTimeString"):
        if noeud.text and noeud.text.strip():
            date_brute = noeud.text.strip()
            break

    entente = next(iter(_descendants(racine, "ApplicableHeaderTradeAgreement")), None)
    vendeur = next(iter(_descendants(entente, "SellerTradeParty")), None) if entente is not None else None
    fournisseur = _premier_texte(vendeur, "Name")
    acheteur = next(iter(_descendants(entente, "BuyerTradeParty")), None) if entente is not None else None
    destinataire = _premier_texte(acheteur, "Name")
    siren = ""
    if vendeur is not None:
        for organisation in _descendants(vendeur, "SpecifiedLegalOrganization"):
            siren = _premier_texte(organisation, "ID")
            if siren:
                break
    numero_tva = ""
    if vendeur is not None:
        for taxation in _descendants(vendeur, "SpecifiedTaxRegistration"):
            numero_tva = _premier_texte(taxation, "ID")
            if numero_tva:
                break
    numero_origine = ""
    for reference in _descendants(racine, "InvoiceReferencedDocument"):
        numero_origine = _premier_texte(reference, "IssuerAssignedID")
        if numero_origine:
            break

    reglement = next(iter(_descendants(racine, "ApplicableHeaderTradeSettlement")), None)
    if reglement is None:
        return None

    date_echeance = ""
    for noeud in _descendants(reglement, "DueDateDateTime"):
        date_echeance = _premier_texte(noeud, "DateTimeString") or (noeud.text or "").strip()
        if date_echeance:
            break

    ventilation: list[LigneTVA] = []
    devise = _premier_texte(reglement, "InvoiceCurrencyCode") or "EUR"
    iban = _premier_texte(reglement, "IBANID")
    if not iban:
        for compte in _descendants(reglement, "PayeePartyCreditorFinancialAccount"):
            iban = _premier_texte(compte, "ID")
            if iban:
                break
    autoliquidation = False
    for noeud_taxe in _descendants(reglement, "ApplicableTradeTax"):
        if _premier_texte(noeud_taxe, "CategoryCode").strip().upper() == "AE":
            autoliquidation = True
        taux_texte = _premier_texte(noeud_taxe, "RateApplicablePercent") or "0"
        base_texte = _premier_texte(noeud_taxe, "BasisAmount")
        montant_texte = _premier_texte(noeud_taxe, "CalculatedAmount")
        try:
            taux = _vers_float(taux_texte)
        except ValueError:
            taux = 0.0
        try:
            base = _vers_float(base_texte) if base_texte else 0.0
        except ValueError:
            base = 0.0
        try:
            montant = _vers_float(montant_texte) if montant_texte else 0.0
        except ValueError:
            montant = 0.0
        ventilation.append(LigneTVA(taux=taux, base_ht=base, montant_tva=montant))

    cumul = next(iter(_descendants(reglement, "SpecifiedTradeSettlementHeaderMonetarySummation")), None)
    montant_ht = _premier_texte(cumul, "TaxBasisTotalAmount")
    montant_ttc = _premier_texte(cumul, "GrandTotalAmount")
    montant_tva = _premier_texte(cumul, "TaxTotalAmount")

    if not ventilation:
        try:
            montant_ht_valeur = _vers_float(montant_ht)
        except ValueError:
            montant_ht_valeur = 0.0
        ventilation = [
            LigneTVA(taux=0.0, base_ht=montant_ht_valeur, montant_tva=_vers_float(montant_tva or 0))
        ]

    return _construire(
        fournisseur=fournisseur,
        numero=numero,
        date_brute=date_brute,
        date_echeance=date_echeance,
        montant_ht=montant_ht,
        montant_tva=montant_tva,
        montant_ttc=montant_ttc,
        ventilation=ventilation,
        avoir=code_type in ("381", "396") or _local(racine.tag) == "CreditNote",
        numero_origine=numero_origine,
        devise=devise,
        autoliquidation=autoliquidation,
        destinataire=destinataire,
        siren=siren,
        numero_tva=numero_tva,
        iban=iban,
    )


def _extraire_ubl(racine: ET.Element) -> FactureExtraite | None:
    numero = _premier_texte(racine, "ID")
    date_brute = _premier_texte(racine, "IssueDate")
    date_echeance = _premier_texte(racine, "DueDate") or _premier_texte(
        racine, "PaymentDueDate"
    )
    fournisseur = ""
    for noeud in _descendants(racine, "AccountingSupplierParty"):
        for enfant in noeud.iter():
            if _local(enfant.tag) == "Name" and enfant.text:
                fournisseur = enfant.text.strip()
                break
        if fournisseur:
            break

    destinataire = ""
    for noeud in _descendants(racine, "AccountingCustomerParty"):
        for enfant in noeud.iter():
            if _local(enfant.tag) == "Name" and enfant.text:
                destinataire = enfant.text.strip()
                break
        if destinataire:
            break

    siren = ""
    numero_tva = ""
    for partie in _descendants(racine, "AccountingSupplierParty"):
        for legal in _descendants(partie, "PartyLegalEntity"):
            siren = _premier_texte(legal, "CompanyID")
            if siren:
                break
        for taxation in _descendants(partie, "PartyTaxScheme"):
            numero_tva = _premier_texte(taxation, "CompanyID")
            if numero_tva:
                break
        if siren or numero_tva:
            break
    iban = ""
    for compte in _descendants(racine, "PayeeFinancialAccount"):
        iban = _premier_texte(compte, "ID")
        if iban:
            break

    numero_origine = ""
    for reference in _descendants(racine, "BillingReference"):
        document_reference = next(
            iter(_descendants(reference, "InvoiceDocumentReference")), None
        )
        numero_origine = _premier_texte(document_reference, "ID")
        if numero_origine:
            break

    devise = _premier_texte(racine, "DocumentCurrencyCode") or "EUR"
    autoliquidation = any(
        _premier_texte(noeud, "ID").strip().upper() == "AE"
        for noeud in _descendants(racine, "TaxCategory")
    )

    ventilation: list[LigneTVA] = []
    for sous_total in _descendants(racine, "TaxSubtotal"):
        try:
            taux = _vers_float(_premier_texte(sous_total, "Percent") or 0)
        except ValueError:
            taux = 0.0
        try:
            base = _vers_float(_premier_texte(sous_total, "TaxableAmount") or 0)
        except ValueError:
            base = 0.0
        try:
            montant = _vers_float(_premier_texte(sous_total, "TaxAmount") or 0)
        except ValueError:
            montant = 0.0
        ventilation.append(LigneTVA(taux=taux, base_ht=base, montant_tva=montant))

    total = next(iter(_descendants(racine, "LegalMonetaryTotal")), None)
    montant_ht = _premier_texte(total, "TaxExclusiveAmount")
    montant_ttc = _premier_texte(total, "PayableAmount") or _premier_texte(total, "TaxInclusiveAmount")
    # En UBL, « TaxTotal » est un conteneur : le montant se trouve dans son
    # enfant « TaxAmount ». Lire le conteneur donnait toujours une chaine vide.
    montant_tva = ""
    for noeud_taxe in _descendants(racine, "TaxTotal"):
        texte = _premier_texte(noeud_taxe, "TaxAmount")
        if texte:
            montant_tva = texte
            break

    if not ventilation:
        try:
            base_valeur = _vers_float(montant_ht)
        except ValueError:
            base_valeur = 0.0
        try:
            tva_valeur = _vers_float(montant_tva)
        except ValueError:
            tva_valeur = 0.0
        ventilation = [LigneTVA(taux=0.0, base_ht=base_valeur, montant_tva=tva_valeur)]

    return _construire(
        fournisseur=fournisseur,
        numero=numero,
        date_brute=date_brute,
        date_echeance=date_echeance,
        montant_ht=montant_ht,
        montant_tva=montant_tva,
        montant_ttc=montant_ttc,
        ventilation=ventilation,
        avoir=_local(racine.tag) == "CreditNote",
        numero_origine=numero_origine,
        devise=devise,
        autoliquidation=autoliquidation,
        destinataire=destinataire,
        siren=siren,
        numero_tva=numero_tva,
        iban=iban,
    )


def _construire(
    *,
    fournisseur: str,
    numero: str,
    date_brute: str,
    date_echeance: str = "",
    montant_ht: str,
    montant_tva: str,
    montant_ttc: str,
    ventilation: list[LigneTVA],
    avoir: bool,
    numero_origine: str = "",
    devise: str = "EUR",
    autoliquidation: bool = False,
    destinataire: str = "",
    siren: str = "",
    numero_tva: str = "",
    iban: str = "",
) -> FactureExtraite | None:
    """Assemble une FactureExtraite a partir de valeurs texte.

    Le montant de TVA total est recalcule depuis la ventilation quand celle-ci
    est renseignee, afin de rester coherent avec le detail par taux.
    """
    date_iso = _normaliser_date(date_brute)
    if date_iso is None:
        logger.warning("Date Factur-X illisible : %r", date_brute)
        return None

    total_ventilation = round(sum(ligne.montant_tva for ligne in ventilation), 2)
    try:
        tva_lue = round(_vers_float(montant_tva), 2)
    except ValueError:
        tva_lue = total_ventilation
    tva_finale = tva_lue if abs(tva_lue - total_ventilation) <= 0.02 or total_ventilation == 0 else total_ventilation

    try:
        ht = round(_vers_float(montant_ht), 2)
    except ValueError:
        ht = round(sum(ligne.base_ht for ligne in ventilation), 2)
    try:
        ttc = round(_vers_float(montant_ttc), 2)
    except ValueError:
        ttc = round(ht + tva_finale, 2)

    try:
        echeance_iso = _normaliser_date(date_echeance) or ""
        return FactureExtraite(
            fournisseur_brut=fournisseur or "INCONNU",
            numero_facture=numero or "",
            date_facture=date_iso,
            date_echeance=echeance_iso,
            montant_ht=ht,
            ventilation_tva=ventilation,
            montant_tva_total=tva_finale,
            montant_ttc=ttc,
            est_un_avoir=avoir,
            type_document="avoir" if avoir else "facture",
            numero_facture_origine=numero_origine,
            devise=devise,
            autoliquidation=autoliquidation,
            destinataire=destinataire,
            siren=siren,
            numero_tva=numero_tva,
            iban=iban,
        )
    except ValueError as exc:
        logger.warning("Donnees Factur-X invalides : %s", exc)
        return None


def _normaliser_date(texte: str) -> str | None:
    """Accepte AAAA-MM-JJ, AAAAMMJJ (format 102 Factur-X), JJ/MM/AAAA."""
    nettoye = "".join(ch for ch in str(texte or "") if ch.isdigit() or ch in "-/.")
    nettoye = nettoye.strip()
    if not nettoye:
        return None
    formats = ("%Y-%m-%d", "%Y%m%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%Y/%m/%d")
    for format_ in formats:
        try:
            return time.strftime("%Y-%m-%d", time.strptime(nettoye, format_))
        except ValueError:
            continue
    return None


# ---------------------------------------------------------------------------
# Chemin 2 : Gemini
# ---------------------------------------------------------------------------
_PROMPT = """Tu es un comptable expert. Analyse ce PDF de facture fournisseur
(commerce de moto) et extrais les donnees demandees, sans inventer.
N'effectue aucune conversion de devise.

Regles strictes :
- `numero_facture` : le numero exact imprime, sans le mot "FACTURE" ni "AVOIR".
- `date_facture` : date d'emission au format AAAA-MM-JJ.
- `date_echeance` : date limite de paiement au format AAAA-MM-JJ. Recopie la date
  indiquee sur le document ; si seule une duree de paiement claire est ecrite
  (par exemple « payable sous 30 jours »), ajoute cette duree a la date
  d'emission. Chaine vide si aucune echeance n'est indiquee. Ne devine pas.
- `montant_ht` : total hors taxes. `montant_ttc` : total toutes taxes comprises.
- `ventilation_tva` : une entree par taux de TVA present (20, 10, 5.5, 0).
  `taux` est un pourcentage (20.0 et non 0.2). Les montants sont dans la
  devise de la facture (euros par defaut), positifs, avec un point decimal.
- `montant_tva_total` : somme des TVA (0 si franchise de TVA).
- `type_document` : nature exacte du document, sans interpretation :
  "facture" (facture, invoice), "avoir" (avoir / credit note),
  "devis" (devis / quotation / proforma), "bon_de_livraison" (bon de
  livraison / delivery note / BL) ou "autre". Une simple mention « devis » ou
  « bon de livraison » sur le document impose ce type, meme si des montants
  sont presents.
- `est_un_avoir` : true uniquement pour un avoir / credit note / note de credit.
- `numero_facture_origine` : uniquement pour un avoir, le numero exact de la
  facture d'origine qu'il annule, sans le mot "FACTURE". Mets une chaine vide
  pour une facture ou si le document ne cite pas de facture d'origine.
- `devise` : code ISO 4217 de la monnaie (EUR, GBP, USD, CHF...). Mets "EUR"
  si la facture est en euros ou si aucune monnaie n'est visible. Ne convertis
  jamais les montants.
- `autoliquidation` : true uniquement si la facture indique que la TVA est due
  par le client (mention « autoliquidation », « reverse charge » ou « TVA
  intracommunautaire due par l'acheteur »). Une simple mention du numero de
  TVA intracommunautaire du fournisseur ou une TVA normale ne suffit pas :
  mets false.
- `destinataire` : le nom du client / destinataire de la facture (l'entreprise
  acheteuse, pas le fournisseur), sans son adresse. Chaine vide si absent.
- `siren` : le SIREN (9 chiffres) ou le SIRET du fournisseur, chiffres seuls,
  tel qu'imprime pres du nom du fournisseur. Chaine vide si absent.
- `numero_tva` : le numero de TVA intracommunautaire du fournisseur tel
  qu'imprime (par exemple FR12345678901). Chaine vide si absent.
- `iban` : l'IBAN du fournisseur sur lequel payer la facture, sans espaces.
  Chaine vide si absent.
Si une valeur est absente du document, mets 0 pour les montants et une chaine
vide pour les textes. Ne reponds que par le JSON du schema."""

#: Rappel du format attendu, transmis aux fournisseurs qui n'acceptent pas
#: de schema structure directement (Claude).
_SCHEMA_JSON = (
    "Format de reponse impose (objet JSON unique, aucun texte autour) :\n"
    + json.dumps(FactureExtraite.model_json_schema(), ensure_ascii=False)
)

_verrou_api = threading.Lock()
_dernier_appel: float = 0.0
_correspondance_modeles: dict[str, str] = {}

#: Mis a True si le modele courant refuse `thinking_budget=0` (certains modeles
#: imposent une reflexion interne) : on renvoie alors sans cette option
#: plutot que d'echouer.
_sans_thinking: bool = False


def _construire_config(types: Any) -> Any:
    """Configuration d'appel Gemini : schema strict, temperature 0, sans reflexion.

    Le `thinking_budget=0` evite que le modele consomme des tokens de raisonnement
    (factures et comptes) et reduit donc fortement le cout de chaque appel.
    """
    options: dict[str, Any] = {
        "response_mime_type": "application/json",
        "response_schema": FactureExtraite,
        "temperature": 0.0,
    }
    if not _sans_thinking:
        options["thinking_config"] = types.ThinkingConfig(thinking_budget=0)
    return types.GenerateContentConfig(**options)


def _respecter_pause() -> None:
    """Impose une pause entre deux appels (palier gratuit Gemini)."""
    global _dernier_appel
    with _verrou_api:
        ecoule = time.monotonic() - _dernier_appel
        reste = PAUSE_API_SECONDES - ecoule
        if _dernier_appel and reste > 0:
            logger.info("Palier gratuit : pause de %.1f s avant l'appel Gemini.", reste)
            time.sleep(reste)
        _dernier_appel = time.monotonic()


#: Signatures des incidents temporaires qui meritent une nouvelle tentative
#: (quota du palier gratuit, service surcharge, coupure reseau passagere).
_MOTIFS_PASSAGERS = (
    "429",
    "resource_exhausted",
    "rate limit",
    "quota",
    "500",
    "502",
    "503",
    "504",
    "unavailable",
    "deadline_exceeded",
    "overloaded",
    "internal error",
    "timeout",
    "temporarily",
)


def _est_erreur_passagere(exc: Exception) -> bool:
    """Vrai pour un incident temporaire (nouvelle tentative utile)."""
    texte = str(exc).lower()
    return any(motif in texte for motif in _MOTIFS_PASSAGERS)


def _est_surcharge_gemini(exc: Exception) -> bool:
    """Vrai si Gemini signale un modele sature (503/504) a remplacer vite."""
    texte = str(exc).lower()
    if any(
        motif in texte for motif in ("unavailable", "overloaded", "deadline_exceeded")
    ):
        return True
    return re.search(r"\b(?:503|504)\b", texte) is not None


def _delai_avant_reessai(
    exc: Exception, tentative: int, delais: tuple[float, ...], autre_modele: bool
) -> float:
    """Attente avant un nouvel essai : nulle si un modele sature est remplace."""
    if autre_modele and _est_surcharge_gemini(exc):
        return 0.0
    return delais[min(tentative - 1, len(delais) - 1)]


def _refuse_le_thinking(exc: Exception) -> bool:
    """Vrai si l'erreur vient de l'option `thinking_budget=0` non supportee.

    Les modeles recents refusent cette option par une erreur 400 tres generique
    (« Request contains an invalid argument »), sans jamais citer le mot
    « thinking » : on reessaie donc une fois sans l'option des qu'un 400 arrive.
    """
    texte = str(exc).lower()
    if "thinking" in texte and ("400" in texte or "invalid" in texte or "not supported" in texte):
        return True
    return "400" in texte or "invalid_argument" in texte


#: Liste des modeles lue une seule fois par execution (elle ne change pas).
_modeles_vus: list[str] | None = None


def _modeles_disponibles(client: Any) -> list[str]:
    """Liste les modeles Gemini utilisables avec la cle courante."""
    global _modeles_vus
    if _modeles_vus is not None:
        return _modeles_vus
    noms: list[str] = []
    try:
        for modele in client.models.list():
            nom = getattr(modele, "name", "") or ""
            if nom:
                noms.append(nom.replace("models/", ""))
    except Exception as exc:  # pragma: no cover - reseau
        logger.debug("Listage des modeles impossible : %s", exc)
        return noms  # pas de cache : nouvel essai possible au prochain appel
    _modeles_vus = noms
    return noms


#: Variantes de modeles qui generent autre chose que du texte : jamais
#: retenues par le repli automatique.
_VARIANTES_EXCLUES = (
    "image",
    "tts",
    "audio",
    "live",
    "omni",
    "nano",
    "deep-research",
    "antigravity",
    "preview",
    "exp",
)


def _resoudre_modele(client: Any, demande: str) -> str:
    """Retourne un modele exploitable, en repli si `demande` n'existe pas.

    Le repli privilegie la variante « lite » (la moins chere) puis les noms les
    plus courts, pour rester sur le modele le plus economique disponible.
    """
    if demande in _correspondance_modeles:
        return _correspondance_modeles[demande]
    disponibles = _modeles_disponibles(client)
    retenu = demande
    if disponibles and demande not in disponibles:
        candidats = [
            nom
            for nom in disponibles
            if "flash" in nom
            and "latest" not in nom
            and not any(exclu in nom for exclu in _VARIANTES_EXCLUES)
        ]
        candidats.sort(key=lambda nom: ("lite" not in nom, len(nom), nom))
        if not candidats:
            candidats = [nom for nom in disponibles if "flash" in nom] or disponibles
        retenu = candidats[0]
        logger.warning(
            "Le modele %s n'est pas disponible avec cette cle : repli sur %s. "
            "Definissez GEMINI_MODEL dans .env pour figer le choix.",
            demande,
            retenu,
        )
    _correspondance_modeles[demande] = retenu
    return retenu


#: Modeles qui ont repondu « n'existe plus » : inutile de les reessayer.
_modeles_inexistants: set[str] = set()


def _version_modele(nom: str) -> tuple[int, ...]:
    """Numero de version d'un nom de modele (« gemini-3.5-flash-lite » -> 3, 5)."""
    trouve = re.search(r"gemini-(\d+(?:\.\d+)*)", nom)
    if not trouve:
        return (0,)
    return tuple(int(partie) for partie in trouve.group(1).split("."))


def _modele_disparu(exc: Exception) -> bool:
    """Vrai si Google ne propose plus ce modele (erreur 404 / NOT_FOUND)."""
    texte = str(exc).lower()
    return "not_found" in texte or "no longer available" in texte or "404" in texte


def _modeles_de_repli(client: Any, principal: str) -> list[str]:
    """Autres modeles de texte a essayer quand le premier est surcharge.

    Une erreur 503 vient presque toujours d'un modele sature : passer tout de
    suite a un autre modele evite d'attendre des minutes pour rien. Les
    versions les plus recentes sont essayees d'abord, les modeles deja
    refuses par Google sont ecartes.
    """
    candidats = [
        nom
        for nom in _modeles_disponibles(client)
        if nom != principal
        and nom not in _modeles_inexistants
        and "flash" in nom
        and "latest" not in nom
        and not any(exclu in nom for exclu in _VARIANTES_EXCLUES)
    ]
    candidats.sort(
        key=lambda nom: (
            tuple(-valeur for valeur in _version_modele(nom)),
            "lite" not in nom,
        )
    )
    return candidats[:3]


def extraire_avec_gemini(
    chemin_pdf: Any, model: str | None = None, cle_api: str | None = None
) -> FactureExtraite | None:
    """Envoie le PDF a Gemini et retourne la facture structuree (ou None)."""
    charger_env()
    cle_api = (cle_api or "").strip() or get_gemini_api_key()
    _noter_erreur("")
    if not cle_api:
        logger.error(
            "GEMINI_API_KEY absente : impossible d'analyser %s. "
            "Renseignez la cle dans .env ou fournissez un PDF Factur-X.",
            getattr(chemin_pdf, "name", chemin_pdf),
        )
        _noter_erreur(
            "Aucune clé Gemini n'est enregistrée : ouvrez les réglages et ajoutez "
            "votre clé, ou utilisez une facture Factur-X."
        )
        return None

    try:
        from google import genai
        from google.genai import types
    except ImportError:
        logger.error("Paquet google-genai absent : pip install -r requirements.txt.")
        _noter_erreur(
            "Le module Gemini n'est pas installé : réinstallez le logiciel avec "
            "les dépendances complètes."
        )
        return None

    modele_demande = model or get_gemini_model()
    try:
        client = genai.Client(
            api_key=cle_api,
            # Le SDK attend des millisecondes. Sans cette limite, une reponse
            # perdue laisserait le tri bloque indefiniment.
            http_options=types.HttpOptions(timeout=DELAI_GEMINI_SECONDES * 1000),
        )
    except Exception as exc:
        logger.error("Initialisation du client Gemini impossible : %s", exc)
        _noter_erreur(
            "La connexion à Gemini n'a pas pu être préparée. Vérifiez votre "
            "connexion Internet, puis réessayez."
        )
        return None

    chemin = Path(chemin_pdf)
    contenu = chemin.read_bytes()
    modele = _resoudre_modele(client, modele_demande)
    # Le modele economique d'abord, puis d'autres : si l'un est sature, un autre
    # repond souvent tout de suite.
    restants = [
        nom
        for nom in [modele] + _modeles_de_repli(client, modele)
        if nom not in _modeles_inexistants
    ]
    tentatives = 0
    tentatives_max = 6
    #: Attentes courtes : un 503 dure quelques secondes, pas deux minutes.
    delais = (2.0, 4.0, 8.0, 12.0, 20.0)

    while restants and tentatives < tentatives_max:
        modele_courant = restants[0]
        tentatives += 1
        _respecter_pause()
        try:
            reponse = client.models.generate_content(
                model=modele_courant,
                contents=[  # type: ignore[arg-type]
                    types.Part.from_bytes(data=contenu, mime_type="application/pdf"),
                    _PROMPT,
                ],
                config=_construire_config(types),
            )
            donnees = getattr(reponse, "parsed", None)
            if donnees is None:
                texte = (getattr(reponse, "text", None) or "").strip()
                if not texte:
                    logger.warning("Reponse Gemini vide pour %s.", chemin_pdf)
                    _noter_erreur(
                        "Gemini a renvoyé une réponse vide : réessayez dans un "
                        "instant ou vérifiez la lisibilité du PDF."
                    )
                    return None
                donnees = FactureExtraite.model_validate(json.loads(_extraire_json(texte)))
            elif isinstance(donnees, dict):
                donnees = FactureExtraite.model_validate(donnees)
            return donnees

        except Exception as exc:
            if not _sans_thinking and _refuse_le_thinking(exc):
                globals()["_sans_thinking"] = True
                logger.warning(
                    "Le modele %s n'accepte pas thinking_budget=0 : nouvel essai sans cette option.",
                    modele_courant,
                )
                continue
            if _modele_disparu(exc):
                # Le modele a ete retire par Google : on l'oublie et on passe
                # au suivant, sans faire attendre l'utilisateur.
                _modeles_inexistants.add(modele_courant)
                if restants[0] == modele_courant:
                    restants.pop(0)
                else:
                    restants.remove(modele_courant)
                logger.warning(
                    "Le modele %s n'est plus propose par Google : %s",
                    modele_courant,
                    f"essai de {restants[0]}." if restants else "aucun autre modele.",
                )
                continue
            if _est_erreur_passagere(exc) and tentatives < tentatives_max:
                suivant = restants[1] if len(restants) > 1 else modele_courant
                # Un modele sature (503/504) se remplace tout de suite par un
                # autre : attendre ne ferait que ralentir le tri.
                delai = _delai_avant_reessai(
                    exc,
                    tentatives,
                    delais,
                    autre_modele=suivant != modele_courant,
                )
                logger.warning(
                    "Gemini momentanement indisponible (tentative %d/%d, modele %s) : "
                    "nouvel essai%s%s (%s)",
                    tentatives,
                    tentatives_max,
                    modele_courant,
                    f" dans {delai:.0f} s" if delai else " tout de suite",
                    f" avec {suivant}" if suivant != modele_courant else "",
                    str(exc).split("{")[0].strip()[:90],
                )
                if delai:
                    time.sleep(delai)
                # Le modele sature passe en dernier : un autre peut repondre.
                restants.append(restants.pop(0))
                continue
            logger.error("Echec de l'extraction Gemini pour %s : %s", chemin_pdf, exc)
            _noter_erreur(
                "Gemini n'a pas pu lire ce PDF. Vérifiez la clé d'accès et la "
                "connexion Internet, puis réessayez."
            )
            return None
    logger.error(
        "Gemini n'a pas répondu après %d tentatives pour %s.", tentatives, chemin_pdf
    )
    _noter_erreur(
        f"Gemini est resté indisponible après {tentatives} tentatives. "
        "Attendez quelques minutes puis relancez le tri."
    )
    return None


def extraire_avec_claude(
    chemin_pdf: Any, cle_api: str | None = None, modele: str | None = None
) -> FactureExtraite | None:
    """Envoie le PDF a Claude (Anthropic) et retourne la facture structuree."""
    cle = (cle_api or "").strip()
    if not cle:
        logger.error(
            "Aucune cle d'acces Claude enregistree : impossible d'analyser %s. "
            "Renseignez-la dans les reglages de l'application.",
            Path(chemin_pdf).name,
        )
        return None

    try:
        import anthropic
        from anthropic import Anthropic
    except ImportError:
        logger.error("Paquet anthropic absent : pip install -r requirements.txt.")
        return None

    modele_retenu = modele or (os.getenv("CLAUDE_MODEL") or "").strip() or "claude-sonnet-4-5"
    chemin = Path(chemin_pdf)
    contenu = base64.standard_b64encode(chemin.read_bytes()).decode("ascii")

    try:
        client = Anthropic(api_key=cle)
        reponse = client.messages.create(
            model=modele_retenu,
            max_tokens=4000,
            temperature=0.0,  # type: ignore[call-overload]
            system="Tu es un comptable expert. Tu reponds uniquement en JSON strict, sans texte autour.",
            messages=[
                {
                    "role": "user",
                    "content": [
                        {
                            "type": "document",
                            "source": {
                                "type": "base64",
                                "media_type": "application/pdf",
                                "data": contenu,
                            },
                        },
                        {"type": "text", "text": _PROMPT + "\n\n" + _SCHEMA_JSON} ,
                    ],
                }
            ],
        )
        texte = "".join(
            bloc.text for bloc in reponse.content if getattr(bloc, "type", "") == "text"
        ).strip()
        return FactureExtraite.model_validate_json(_extraire_json(texte))
    except anthropic.APIError as exc:
        logger.error("Claude a refuse la requete pour %s : %s", chemin.name, exc)
    except (ValueError, json.JSONDecodeError) as exc:
        logger.error("Reponse de Claude illisible pour %s : %s", chemin.name, exc)
    except Exception as exc:  # reseau, quota, modele indisponible
        logger.error("Echec de l'extraction Claude pour %s : %s", chemin.name, exc)
    return None


def _extraire_json(texte: str) -> str:
    """Isole l'objet JSON d'une reponse qui contiendrait du texte autour."""
    debut = texte.find("{")
    fin = texte.rfind("}")
    if debut == -1 or fin == -1 or fin <= debut:
        raise ValueError("aucun objet JSON dans la reponse")
    return texte[debut : fin + 1]


# ---------------------------------------------------------------------------
# Orchestration des deux chemins
# ---------------------------------------------------------------------------
def extraire_facture(
    chemin_pdf: Any,
    utiliser_ia: bool = True,
    fournisseur_ia: str = "gemini",
    cle_api: str | None = None,
) -> tuple[FactureExtraite | None, str]:
    """Extrait une facture et retourne (donnees, source).

    `source` vaut "Factur-X" quand le PDF embarque deja les donnees, sinon
    "IA Gemini" ou "IA Claude". En cas d'echec complet, la donnee est None.
    """
    chemin = Path(chemin_pdf)

    brut_xml = lire_xml_facturx(chemin)
    if brut_xml:
        donnees = extraire_depuis_xml(brut_xml)
        if donnees is not None:
            logger.info("Factur-X lu sans IA : %s", chemin.name)
            return donnees, "Factur-X"
        logger.warning("Factur-X present mais incomplet : repli sur l'IA.")

    if not utiliser_ia:
        return None, "Aucune"

    fournisseur = (fournisseur_ia or "gemini").strip().lower()
    if fournisseur == "claude":
        donnees = extraire_avec_claude(chemin, cle_api=cle_api)
        return (donnees, "IA Claude") if donnees is not None else (None, "Aucune")

    donnees = extraire_avec_gemini(chemin, cle_api=cle_api)
    if donnees is not None:
        return donnees, "IA Gemini"
    return None, "Aucune"
