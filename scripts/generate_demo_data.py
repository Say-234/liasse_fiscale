"""Génère un classeur OHADA synthétique pour les tests et la démonstration."""

from __future__ import annotations

import argparse
from pathlib import Path

from openpyxl import Workbook, load_workbook

RACINE = Path(__file__).resolve().parents[1]
SORTIE_PAR_DEFAUT = RACINE / "samples" / "demo_ohada_2025.xlsx"
RAISON_SOCIALE_DEMO = "SOCIETE DEMO BTP SARL"
IFU_DEMO = "0000000000000"


def _creer_bilan(classeur: Workbook) -> None:
    feuille = classeur.create_sheet("BILAN")
    entetes = (
        "REF",
        "ACTIF",
        "NOTE",
        "BRUT N",
        "AMORT./DEPREC.",
        "NET N",
        "NET N-1",
        "REF",
        "PASSIF",
        "NOTE",
        "NET N",
        "NET N-1",
    )
    for colonne, valeur in enumerate(entetes, start=1):
        feuille.cell(row=9, column=colonne, value=valeur)

    actifs = {
        "AD": (
            "Immobilisations incorporelles",
            2_500_000,
            500_000,
            2_000_000,
            1_800_000,
        ),
        "AE": ("Frais de développement", 2_500_000, 500_000, 2_000_000, 1_800_000),
        "AI": (
            "Immobilisations corporelles",
            30_000_000,
            5_000_000,
            25_000_000,
            23_000_000,
        ),
        "AM": (
            "Matériel et équipements",
            30_000_000,
            5_000_000,
            25_000_000,
            23_000_000,
        ),
        "AZ": ("Total actif immobilisé", 32_500_000, 5_500_000, 27_000_000, 24_800_000),
        "BG": (
            "Créances et emplois assimilés",
            18_000_000,
            1_000_000,
            17_000_000,
            16_000_000,
        ),
        "BI": ("Clients", 13_000_000, 1_000_000, 12_000_000, 11_000_000),
        "BJ": ("Autres créances", 5_000_000, 0, 5_000_000, 5_000_000),
        "BK": ("Total actif circulant", 18_000_000, 1_000_000, 17_000_000, 16_000_000),
        "BS": ("Banques et caisse", 15_000_000, 0, 15_000_000, 12_000_000),
        "BT": ("Total trésorerie-actif", 15_000_000, 0, 15_000_000, 12_000_000),
        "BZ": ("Total général", 65_500_000, 6_500_000, 59_000_000, 52_800_000),
    }
    passifs = {
        "CA": ("Capital", 20_000_000, 20_000_000),
        "CH": ("Report à nouveau", 5_000_000, 2_000_000),
        "CJ": ("Résultat net de l'exercice", 8_000_000, 6_000_000),
        "CP": ("Total capitaux propres", 33_000_000, 28_000_000),
        "DA": ("Emprunts et dettes financières", 10_000_000, 12_000_000),
        "DF": ("Total ressources stables", 43_000_000, 40_000_000),
        "DJ": ("Fournisseurs d'exploitation", 8_000_000, 7_800_000),
        "DK": ("Dettes fiscales et sociales", 8_000_000, 5_000_000),
        "DP": ("Total passif circulant", 16_000_000, 12_800_000),
        "DT": ("Trésorerie-passif", 0, 0),
        "DZ": ("Total général", 59_000_000, 52_800_000),
    }
    lignes_bilan = {
        11: ("AD", "CA"),
        12: ("AE", "CB"),
        13: ("AF", "CD"),
        14: ("AG", "CE"),
        15: ("AH", "CF"),
        16: ("AI", "CG"),
        17: ("AJ", "CH"),
        18: ("AK", "CJ"),
        19: ("AL", "CL"),
        20: ("AM", "CM"),
        21: ("AN", "CP"),
        22: ("AP", "DA"),
        23: ("AQ", "DB"),
        24: ("AR", "DC"),
        25: ("AS", "DD"),
        26: ("AZ", "DF"),
        27: ("BA", "DH"),
        28: ("BB", "DI"),
        29: ("BG", "DJ"),
        30: ("BH", "DK"),
        31: ("BI", "DM"),
        32: ("BJ", "DN"),
        33: ("BK", "DP"),
        35: ("BQ", "DQ"),
        36: ("BR", "DR"),
        37: ("BS", "DT"),
        38: ("BU", "DV"),
        39: ("BZ", "DZ"),
    }

    for ligne, (ref_actif, ref_passif) in lignes_bilan.items():
        if ref_actif in actifs:
            libelle, brut, amortissement, net_n, net_n1 = actifs[ref_actif]
            valeurs_actif = (
                ref_actif,
                libelle,
                None,
                brut,
                amortissement,
                net_n,
                net_n1,
            )
            for colonne, valeur in enumerate(valeurs_actif, start=1):
                feuille.cell(row=ligne, column=colonne, value=valeur)

        if ref_passif in passifs:
            libelle, net_n, net_n1 = passifs[ref_passif]
            valeurs_passif = (ref_passif, libelle, None, net_n, net_n1)
            for colonne, valeur in enumerate(valeurs_passif, start=8):
                feuille.cell(row=ligne, column=colonne, value=valeur)


def _creer_resultat(classeur: Workbook) -> None:
    feuille = classeur.create_sheet("RESULTAT")
    for colonne, valeur in enumerate(
        ("REF", "Libellé", "Signe", None, "N", "N-1"), start=1
    ):
        feuille.cell(row=9, column=colonne, value=valeur)

    postes = {
        11: ("TA", "Ventes", "+", None, 120_000_000, 110_000_000),
        12: ("RA", "Achats de marchandises", "-", None, 70_000_000, 65_000_000),
        29: ("RH", "Autres charges", "-", None, 10_000_000, 9_000_000),
        30: ("RI", "Impôts et taxes", "-", None, 2_000_000, 2_000_000),
        33: ("RK", "Charges financières", "-", None, 20_000_000, 18_000_000),
        38: ("TK", "Produits financiers", "+", None, 1_000_000, 1_000_000),
        41: ("RM", "Dotations aux provisions", "-", None, 5_000_000, 4_000_000),
        51: ("RS", "Impôt sur le résultat", "-", None, 6_000_000, 7_000_000),
        52: ("XI", "Résultat net", "", None, 8_000_000, 6_000_000),
    }
    for ligne, valeurs in postes.items():
        for colonne, valeur in enumerate(valeurs, start=1):
            feuille.cell(row=ligne, column=colonne, value=valeur)


def _creer_tft(classeur: Workbook) -> None:
    feuille = classeur.create_sheet("TFT")
    for colonne, valeur in enumerate(
        ("N°", "REF", "Libellé", None, None, None, None, "N", "N-1"), start=1
    ):
        feuille.cell(row=9, column=colonne, value=valeur)

    postes = {
        10: ("ZA", "Trésorerie nette au 1er janvier", 12_000_000, 10_000_000),
        12: ("FA", "Capacité d'autofinancement globale", 8_000_000, 6_000_000),
        13: ("FB", "Variation d'actif circulant HAO", 0, 0),
        14: ("FC", "Variation des stocks", 0, 0),
        15: ("FD", "Variation des créances", 0, 0),
        16: ("FE", "Variation du passif circulant", 0, 0),
        21: ("FF", "Acquisitions d'immobilisations incorporelles", 0, 0),
        22: ("FG", "Acquisitions d'immobilisations corporelles", 4_000_000, 3_000_000),
        23: ("FH", "Acquisitions d'immobilisations financières", 0, 0),
        24: ("FI", "Cessions d'immobilisations", 0, 0),
        25: ("FJ", "Autres encaissements d'investissement", 0, 0),
        28: ("FK", "Augmentations de capital", 0, 0),
        29: ("FL", "Subventions d'investissement", 0, 0),
        30: ("FM", "Prélèvements sur le capital", 0, 0),
        31: ("FN", "Dividendes versés", 0, 0),
        34: ("FO", "Emprunts", 5_000_000, 4_000_000),
        35: ("FP", "Autres dettes financières", 0, 0),
        36: ("FQ", "Remboursements d'emprunts", 6_000_000, 5_000_000),
        39: ("ZG", "Variation de trésorerie nette", 3_000_000, 2_000_000),
        40: ("ZH", "Trésorerie nette au 31 décembre", 15_000_000, 12_000_000),
    }
    for ligne, (ref, libelle, montant_n, montant_n1) in postes.items():
        valeurs = (None, ref, libelle, None, None, None, None, montant_n, montant_n1)
        for colonne, valeur in enumerate(valeurs, start=1):
            feuille.cell(row=ligne, column=colonne, value=valeur)


def _creer_notes(classeur: Workbook) -> None:
    note7 = classeur.create_sheet("NOTE 7")
    for colonne, valeur in enumerate(("Libellé", "N", "N-1"), start=1):
        note7.cell(row=11, column=colonne, value=valeur)
    note7.cell(row=12, column=1, value="Clients (hors réserves de propriété Groupe)")
    note7.cell(row=12, column=2, value=12_000_000)
    note7.cell(row=12, column=3, value=11_000_000)
    note7.cell(row=17, column=1, value="TOTAL BRUT CLIENTS")
    note7.cell(row=17, column=2, value=12_000_000)
    note7.cell(row=17, column=3, value=11_000_000)

    note14 = classeur.create_sheet("NOTE 14")
    for colonne, valeur in enumerate((None, "Libellé", "N", "N-1"), start=1):
        note14.cell(row=9, column=colonne, value=valeur)
    note14.cell(row=10, column=2, value="Report à nouveau")
    note14.cell(row=10, column=3, value=5_000_000)
    note14.cell(row=10, column=4, value=2_000_000)


def generer_demo(chemin_sortie: Path = SORTIE_PAR_DEFAUT) -> Path:
    """Crée puis vérifie un classeur de démonstration entièrement synthétique."""
    chemin_sortie = Path(chemin_sortie)
    chemin_sortie.parent.mkdir(parents=True, exist_ok=True)

    classeur = Workbook()
    informations = classeur.active
    informations.title = "INFORMATIONS"
    informations.append(("Dénomination", RAISON_SOCIALE_DEMO))
    informations.append(("IFU", IFU_DEMO))
    informations.append(("Exercice", 2025))
    informations.append(("Début de période", "01/01/2025"))
    informations.append(("Fin de période", "31/12/2025"))
    informations.append(("Référentiel", "SYSCOHADA révisé"))
    classeur.properties.creator = "easyOHADA - données synthétiques"
    classeur.properties.lastModifiedBy = "easyOHADA"
    classeur.properties.title = "Jeu de démonstration OHADA 2025"
    classeur.properties.subject = "Données fictives, sans dossier client"

    _creer_bilan(classeur)
    _creer_resultat(classeur)
    _creer_tft(classeur)
    _creer_notes(classeur)
    classeur.save(chemin_sortie)
    classeur.close()

    verification = load_workbook(chemin_sortie, read_only=True, data_only=True)
    try:
        informations_verifiees = verification["INFORMATIONS"]
        bilan = verification["BILAN"]
        if (
            informations_verifiees["B1"].value != RAISON_SOCIALE_DEMO
            or informations_verifiees["B2"].value != IFU_DEMO
            or bilan["F39"].value != bilan["K39"].value
            or bilan["G39"].value != bilan["L39"].value
        ):
            raise ValueError("Le classeur de démonstration n'est pas valide.")
    finally:
        verification.close()

    return chemin_sortie


def main() -> None:
    parseur = argparse.ArgumentParser(description=__doc__)
    parseur.add_argument(
        "--output",
        type=Path,
        default=SORTIE_PAR_DEFAUT,
        help="Chemin de sortie (par défaut : samples/demo_ohada_2025.xlsx).",
    )
    arguments = parseur.parse_args()
    chemin = generer_demo(arguments.output)
    print(f"Jeu synthétique créé et vérifié : {chemin}")


if __name__ == "__main__":
    main()
