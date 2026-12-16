#!/usr/bin/env python3
"""Test de bout en bout du pipeline comptable.

Le test s'execute dans un dossier temporaire isole (copie de `main.py`, `src/`
et de `config/fournisseurs.json`) : aucune donnee reelle n'est touchee et aucun
appel reseau n'est effectue.

Trois PDF factices sont generes, chacun contenant un XML Factur-X embarque
(chemin deterministe, sans IA) :

- facture A : BIHR SAS, FA-2026-0417, 2026-11-05, 1 000,00 HT / 200,00 TVA (20 %)
- facture B : MORACO SAS, M-2026-1188, 2026-10-12, 500,00 HT (300 @ 10 % + 200 @ 5,5 %)
- doublon   : A re-generee avec d'autres octets et un autre nom de fichier

Verifications : doublon bloque, tri chronologique du suivi, calcul de TVA,
classement des PDF et idempotence (un second passage ne rajoute rien). Les cas
limites unitaires sont couverts par la suite pytest `tests/`.

Usage :
    python test_pipeline.py
"""

from __future__ import annotations

import os
import shutil
import sqlite3
import subprocess
import sys
import tempfile
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from pypdf import PdfWriter

PROJET = Path(__file__).resolve().parent
#: Bac a sable hors du projet : aucune donnee reelle ne peut etre touchee.
SANDBOX = Path(tempfile.mkdtemp(prefix="tri-factures-test-"))

# ---------------------------------------------------------------------------
# Donnees de reference des 3 PDF de test
# ---------------------------------------------------------------------------
FACTURE_A = {
    "fournisseur": "BIHR SAS",
    "numero": "FA-2026-0417",
    "date": "2026-11-05",
    "type_code": "380",
    "lignes": [(1000.00, 20.0, 200.00)],
    "ht": 1000.00,
    "tva": 200.00,
    "ttc": 1200.00,
}
FACTURE_B = {
    "fournisseur": "MORACO SAS",
    "numero": "M-2026-1188",
    "date": "2026-10-12",
    "type_code": "380",
    "lignes": [(300.00, 10.0, 30.00), (200.00, 5.5, 11.00)],
    "ht": 500.00,
    "tva": 41.00,
    "ttc": 541.00,
}

_echecs: list[str] = []


def verifier(condition: bool, message: str) -> None:
    if condition:
        print(f"  [OK]   {message}")
    else:
        print(f"  [ECHEC] {message}")
        _echecs.append(message)


def _montant(valeur: float) -> str:
    return f"{valeur:.2f}"


def xml_facturx(donnees: dict) -> str:
    """Genere un XML CII (Factur-X) minimal mais valide pour notre parseur."""
    taxes = "\n".join(
        f"""      <ram:ApplicableTradeTax>
        <ram:BasisAmount>{_montant(base)}</ram:BasisAmount>
        <ram:RateApplicablePercent>{taux:g}</ram:RateApplicablePercent>
        <ram:CalculatedAmount>{_montant(tva)}</ram:CalculatedAmount>
      </ram:ApplicableTradeTax>"""
        for base, taux, tva in donnees["lignes"]
    )
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<rsm:CrossIndustryInvoice xmlns:rsm="urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100"
    xmlns:ram="urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100"
    xmlns:udt="urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100">
  <rsm:ExchangedDocument>
    <ram:ID>{donnees["numero"]}</ram:ID>
    <ram:TypeCode>{donnees["type_code"]}</ram:TypeCode>
    <ram:IssueDateTime>
      <udt:DateTimeString format="102">{donnees["date"].replace("-", "")}</udt:DateTimeString>
    </ram:IssueDateTime>
  </rsm:ExchangedDocument>
  <rsm:SupplyChainTradeTransaction>
    <ram:ApplicableHeaderTradeAgreement>
      <ram:SellerTradeParty>
        <ram:Name>{donnees["fournisseur"]}</ram:Name>
      </ram:SellerTradeParty>
    </ram:ApplicableHeaderTradeAgreement>
    <ram:ApplicableHeaderTradeSettlement>
{taxes}
      <ram:SpecifiedTradeSettlementHeaderMonetarySummation>
        <ram:TaxBasisTotalAmount>{_montant(donnees["ht"])}</ram:TaxBasisTotalAmount>
        <ram:TaxTotalAmount>{_montant(donnees["tva"])}</ram:TaxTotalAmount>
        <ram:GrandTotalAmount>{_montant(donnees["ttc"])}</ram:GrandTotalAmount>
      </ram:SpecifiedTradeSettlementHeaderMonetarySummation>
    </ram:ApplicableHeaderTradeSettlement>
  </rsm:SupplyChainTradeTransaction>
</rsm:CrossIndustryInvoice>
"""


def creer_pdf(chemin: Path, donnees: dict, marqueur: str = "") -> Path:
    """Cree un PDF contenant le XML Factur-X en piece jointe."""
    chemin.parent.mkdir(parents=True, exist_ok=True)
    redacteur = PdfWriter()
    redacteur.add_blank_page(width=595, height=842)
    redacteur.add_attachment("factur-x.xml", xml_facturx(donnees).encode("utf-8"))
    if marqueur:
        # Marqueur unique pour obtenir des octets differents (test du 2e verrou).
        redacteur.add_metadata({"/Producer": marqueur})
    with chemin.open("wb") as flux:
        redacteur.write(flux)
    return chemin


# ---------------------------------------------------------------------------
# Bac a sable
# ---------------------------------------------------------------------------
def preparer_sandbox() -> None:
    if SANDBOX.exists():
        shutil.rmtree(SANDBOX)
    SANDBOX.mkdir(parents=True)
    shutil.copy2(PROJET / "main.py", SANDBOX / "main.py")
    shutil.copy2(PROJET / "app_gui.py", SANDBOX / "app_gui.py")
    shutil.copytree(PROJET / "src", SANDBOX / "src")
    (SANDBOX / "config").mkdir()
    # Uniquement la liste des fournisseurs : jamais app_settings.json ni une
    # cle d'API dans le bac a sable.
    shutil.copy2(
        PROJET / "config" / "fournisseurs.json",
        SANDBOX / "config" / "fournisseurs.json",
    )
    (SANDBOX / "entree_factures").mkdir()


def lancer_pipeline() -> subprocess.CompletedProcess:
    """Execute main.py en mode isole (ni Gmail, ni IA, aucun .env)."""
    environnement = {
        cle: valeur
        for cle, valeur in os.environ.items()
        if cle
        not in {
            "GEMINI_API_KEY",
            "GMAIL_ADDRESS",
            "GMAIL_APP_PASSWORD",
            "GEMINI_MODEL",
            "OUTLOOK_CLIENT_ID",
            "OUTLOOK_TENANT",
        }
    }
    return subprocess.run(
        [sys.executable, "main.py", "--sans-gmail", "--sans-ia"],
        cwd=SANDBOX,
        env=environnement,
        capture_output=True,
        text=True,
        timeout=180,
    )


# ---------------------------------------------------------------------------
# Verifications
# ---------------------------------------------------------------------------
def _date_iso(valeur: object) -> str:
    """Ramene une cellule de date (vraie date Excel) au format AAAA-MM-JJ."""
    if isinstance(valeur, datetime):
        return valeur.date().isoformat()
    if isinstance(valeur, date):
        return valeur.isoformat()
    return str(valeur or "")


def lignes_suivi() -> list[tuple]:
    classeur = load_workbook(SANDBOX / "data" / "suivi_factures.xlsx")
    feuille = classeur["Suivi factures"]
    lignes = []
    for ligne in feuille.iter_rows(min_row=2, max_col=8, values_only=True):
        if not ligne[0] or ligne[0] == "TOTAL":
            continue
        lignes.append((_date_iso(ligne[0]),) + tuple(ligne[1:]))
    return lignes


def detail_tva() -> list[tuple]:
    classeur = load_workbook(SANDBOX / "data" / "calcul_tva.xlsx")
    feuille = classeur["Detail"]
    return [
        ligne
        for ligne in feuille.iter_rows(min_row=2, max_col=5, values_only=True)
        if ligne[0]
    ]


def verifier_tri() -> None:
    print("\n2. Suivi des factures (tri chronologique)")
    lignes = lignes_suivi()
    verifier(len(lignes) == 2, f"2 lignes de factures dans le suivi (obtenu : {len(lignes)})")

    dates = [ligne[0] for ligne in lignes]
    verifier(dates == sorted(dates), f"dates triees par ordre croissant {dates}")
    verifier(
        dates == [FACTURE_B["date"], FACTURE_A["date"]],
        f"ordre attendu [12/10 puis 05/11] (obtenu {dates})",
    )

    feuille = load_workbook(SANDBOX / "data" / "suivi_factures.xlsx")["Suivi factures"]
    cellules = [feuille.cell(row=index, column=1) for index in range(2, 4)]
    verifier(
        all(isinstance(cellule.value, (date, datetime)) for cellule in cellules),
        f"vraies dates Excel et non du texte ({[type(c.value).__name__ for c in cellules]})",
    )
    verifier(
        all(cellule.number_format == "dd/mm/yyyy" for cellule in cellules),
        f"format affiche jj/mm/aaaa ({[c.number_format for c in cellules]})",
    )
    if len(lignes) == 2:
        premiere, seconde = lignes
        verifier(premiere[1] == "MORACO", f"fournisseur normalise MORACO (obtenu {premiere[1]})")
        verifier(premiere[2] == FACTURE_B["numero"], "numero de facture MORACO present")
        verifier(
            abs(float(premiere[4]) - FACTURE_B["ht"]) < 1e-6
            and abs(float(premiere[5]) - FACTURE_B["tva"]) < 1e-6
            and abs(float(premiere[6]) - FACTURE_B["ttc"]) < 1e-6,
            f"montants MORACO HT/TVA/TTC = {premiere[4]}/{premiere[5]}/{premiere[6]}",
        )
        verifier(seconde[1] == "BIHR", f"fournisseur normalise BIHR (obtenu {seconde[1]})")
        verifier(
            abs(float(seconde[6]) - FACTURE_A["ttc"]) < 1e-6,
            f"montant TTC BIHR = {seconde[6]}",
        )


def verifier_tva() -> None:
    print("\n3. Tableau de calcul de TVA")
    classeur = load_workbook(SANDBOX / "data" / "calcul_tva.xlsx")
    verifier("Calcul TVA" in classeur.sheetnames, "feuille 'Calcul TVA' presente")
    verifier("Detail" in classeur.sheetnames, "feuille 'Detail' presente")

    feuille = classeur["Calcul TVA"]
    entetes = [cellule for cellule in next(feuille.iter_rows(min_row=1, max_row=1, values_only=True))]
    verifier(
        entetes[0] == "Mois"
        and entetes[1] == "Fournisseurs"
        and "Base 20 %" in entetes
        and "Base 10 %" in entetes
        and "Base 5.5 %" in entetes
        and "Base 0 %" in entetes,
        f"colonnes par taux presentes : {entetes}",
    )

    # Les cellules de la premiere ligne de mois contiennent des formules SUMIFS
    # (equivalent francais de SOMME.SI.ENS).
    premieres = [cellule.value for cellule in feuille[2]]
    formules = [valeur for valeur in premieres if isinstance(valeur, str) and valeur.startswith("=SUMIFS(")]
    verifier(len(formules) == 8, f"8 formules SUMIFS par ligne de mois (obtenu {len(formules)})")
    verifier(
        any('Detail!$C$2:$C$' in formule and '"20"' in formule for formule in formules),
        "critere de taux 20 % reference dans les SUMIFS",
    )
    verifier(
        any('"5.5"' in formule for formule in formules),
        "critere de taux 5,5 % reference dans les SUMIFS",
    )

    # Donnees sources des formules : une ligne par (facture, taux).
    lignes = detail_tva()
    verifier(len(lignes) == 3, f"3 lignes de detail TVA (obtenu {len(lignes)})")
    verifier(
        all(ligne[1] for ligne in lignes),
        f"fournisseur ecrit sur chaque ligne de detail ({[ligne[1] for ligne in lignes]})",
    )

    # Reproduction exacte des criteres SUMIFS pour valider les montants :
    # (mois, fournisseur, taux, base HT, TVA).
    def somme_si(mois: str, taux: str, colonne: int) -> float:
        return round(
            sum(float(ligne[colonne]) for ligne in lignes if ligne[0] == mois and ligne[2] == taux),
            2,
        )

    verifier(abs(somme_si("2026-11", "20", 4) - 200.00) < 1e-6, "TVA 20 % de novembre = 200,00 €")
    verifier(abs(somme_si("2026-10", "10", 4) - 30.00) < 1e-6, "TVA 10 % d'octobre = 30,00 €")
    verifier(abs(somme_si("2026-10", "5.5", 4) - 11.00) < 1e-6, "TVA 5,5 % d'octobre = 11,00 €")
    verifier(abs(somme_si("2026-10", "0", 4)) < 1e-6, "aucune TVA 0 % en octobre")
    verifier(
        abs(
            somme_si("2026-10", "10", 3)
            + somme_si("2026-10", "5.5", 3)
            - FACTURE_B["ht"]
        )
        < 1e-6,
        "bases HT d'octobre = 500,00 €",
    )


def verifier_archives() -> None:
    print("\n4. Classement des PDF dans les dossiers fournisseurs")
    dossiers = {p.name: p for p in (SANDBOX / "archives_fournisseurs").iterdir() if p.is_dir()}
    verifier("BIHR" in dossiers, f"dossier BIHR cree (obtenu {sorted(dossiers)})")
    verifier("MORACO" in dossiers, f"dossier MORACO cree (obtenu {sorted(dossiers)})")

    pdf_bihr = sorted(dossiers["BIHR"].glob("*.pdf")) if "BIHR" in dossiers else []
    pdf_moraco = sorted(dossiers["MORACO"].glob("*.pdf")) if "MORACO" in dossiers else []
    verifier(len(pdf_bihr) == 1, f"1 PDF archive pour BIHR (obtenu {len(pdf_bihr)})")
    verifier(len(pdf_moraco) == 1, f"1 PDF archive pour MORACO (obtenu {len(pdf_moraco)})")

    if pdf_bihr:
        nom = pdf_bihr[0].name
        verifier(
            nom == f"{FACTURE_A['date']}_BIHR_{FACTURE_A['numero']}.pdf",
            f"PDF renomme AAAA-MM-JJ_FOURNISSEUR_NUMERO (obtenu {nom})",
        )
    if pdf_moraco:
        nom = pdf_moraco[0].name
        verifier(
            nom == f"{FACTURE_B['date']}_MORACO_{FACTURE_B['numero']}.pdf",
            f"PDF renomme pour MORACO (obtenu {nom})",
        )

    restants = [p.name for p in (SANDBOX / "entree_factures").iterdir() if p.is_file()]
    verifier(not restants, f"dossier d'entree vide apres traitement (obtenu {restants})")
    verifier(
        not any((SANDBOX / "A_VERIFIER").glob("*.pdf")),
        "aucun fichier en quarantaine A_VERIFIER",
    )


def verifier_doublon() -> None:
    print("\n1. Blocage des doublons")
    ignores = sorted(p.name for p in (SANDBOX / "doublons_ignores").glob("*.pdf"))
    verifier(
        any("doublon" in nom for nom in ignores),
        f"le doublon est deplace dans doublons_ignores/ (obtenu {ignores})",
    )

    connexion = sqlite3.connect(SANDBOX / "data" / "factures.db")
    try:
        total = connexion.execute("SELECT COUNT(*) FROM factures").fetchone()[0]
        cles = connexion.execute(
            "SELECT fournisseur_normalise, numero_facture FROM factures "
            "ORDER BY date_facture"
        ).fetchall()
    finally:
        connexion.close()
    verifier(total == 2, f"2 factures en base, doublon non insere (obtenu {total})")
    verifier(
        cles == [("MORACO", FACTURE_B["numero"]), ("BIHR", FACTURE_A["numero"])],
        f"cles uniques (fournisseur, numero) en base : {cles}",
    )


def verifier_idempotence() -> None:
    """Reinjecte le PDF deja archive, a l'octet pres : le verrou SHA-256 bloque."""
    print("\n5. Idempotence (verrou SHA-256)")
    source = next((SANDBOX / "archives_fournisseurs" / "BIHR").glob("*.pdf"))
    copie = SANDBOX / "entree_factures" / "renvoi_identique.pdf"
    shutil.copy2(source, copie)

    resultat = lancer_pipeline()
    verifier(resultat.returncode == 0, f"2e execution sans erreur (code {resultat.returncode})")

    restant = copie.exists()
    verifier(not restant, "le PDF reinjecte a ete deplace hors de entree_factures/")
    verifier(
        "SHA-256" in resultat.stdout,
        "le journal mentionne le blocage par empreinte SHA-256",
    )
    ignores = [p.name for p in (SANDBOX / "doublons_ignores").glob("*.pdf")]
    verifier("renvoi_identique.pdf" in ignores, f"renvoi_identique.pdf dans doublons_ignores/ ({ignores})")

    lignes = lignes_suivi()
    verifier(len(lignes) == 2, f"toujours 2 lignes Excel (obtenu {len(lignes)})")

    connexion = sqlite3.connect(SANDBOX / "data" / "factures.db")
    try:
        total = connexion.execute("SELECT COUNT(*) FROM factures").fetchone()[0]
    finally:
        connexion.close()
    verifier(total == 2, f"toujours 2 factures en base (obtenu {total})")


def main() -> int:
    print("=== Test de bout en bout du pipeline comptable ===")
    preparer_sandbox()
    verifier(
        not (SANDBOX / "config" / "app_settings.json").exists(),
        "bac a sable sans app_settings.json",
    )
    verifier(
        (SANDBOX / "config" / "fournisseurs.json").exists(),
        "bac a sable avec fournisseurs.json",
    )

    entree = SANDBOX / "entree_factures"
    # A est traitee en premier (ordre alphabetique) mais est la plus recente :
    # le tri Excel doit malgre tout la placer apres B.
    creer_pdf(entree / "a_facture_bihr.pdf", FACTURE_A)
    creer_pdf(entree / "b_facture_moraco.pdf", FACTURE_B)
    creer_pdf(entree / "z_doublon_bihr_0417.pdf", FACTURE_A, marqueur="regeneration-doublon")

    print("\n0. Execution du pipeline")
    resultat = lancer_pipeline()
    if resultat.returncode != 0:
        print(resultat.stdout[-4000:])
        print(resultat.stderr[-4000:])
    verifier(resultat.returncode == 0, f"main.py termine avec le code 0 (obtenu {resultat.returncode})")

    if (SANDBOX / "data" / "suivi_factures.xlsx").exists():
        verifier_doublon()
        verifier_tri()
        verifier_tva()
        verifier_archives()
        verifier_idempotence()
    else:
        print(resultat.stdout[-4000:])
        verifier(False, "data/suivi_factures.xlsx genere")

    print("\n" + "=" * 58)
    if _echecs:
        print(f"ECHEC : {len(_echecs)} verification(s) en echec")
        for echec in _echecs:
            print(f"  - {echec}")
        return 1
    print("SUCCES : toutes les verifications sont passees")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
