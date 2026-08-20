"""
Anonymise samples/OHADAr HF 2025.xlsx -> tests/fixtures/perfecto_anonymise.xlsx

Usage ponctuel (non testé unitairement) :
    python scripts/anonymiser_fixture.py

Principe :
- Le fichier source ne contient AUCUNE donnée d'identification d'entité
  remplie (dénomination sociale, IFU, adresse... sont vides dans le
  classeur réel). Les "tiers" au sens SYSCOHADA sont donc les libellés de
  comptes de tiers (Clients, Fournisseurs, Personnel, Etat, Organismes
  sociaux, etc.) portés par les feuilles NOTE X — ce sont ces libellés
  qui sont bruités ici (casse, accents, abréviations), pas des noms de
  personnes/sociétés qui n'existent pas dans le fichier.
- Les montants sont mis à l'échelle par un facteur ENTIER unique appliqué
  uniformément à toutes les cellules "montant" repérées. Un facteur entier
  appliqué de façon uniforme préserve *exactement* (sans aucune erreur
  d'arrondi) toutes les relations linéaires du fichier : sommes, totaux,
  différences, et donc l'équilibre ACTIF = PASSIF du bilan, quelle que
  soit la profondeur des agrégations (BZ/DZ, sous-totaux intermédiaires).
  Les colonnes non-montant (codes NOTE, Variation en %, REF SYSCOHADA)
  sont explicitement exclues du grattage.
- Les codes de comptes SYSCOHADA (colonnes REF), les noms d'onglets et la
  structure des colonnes ne sont jamais modifiés.
"""
from __future__ import annotations

import sys
import unicodedata
from difflib import SequenceMatcher
from pathlib import Path
from random import Random

import openpyxl

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT))
from easyOHADA import NOTES_CONFIG, NOTE34_MAP  # noqa: E402

SRC = REPO_ROOT / "samples" / "OHADAr HF 2025.xlsx"
DEST = REPO_ROOT / "tests" / "fixtures" / "perfecto_anonymise.xlsx"

SCALE = 3  # facteur d'échelle entier -> exact, aucun arrondi possible
SEED = 20260817  # fixe -> fixture reproductible d'une exécution à l'autre

# Feuilles servant d'ancre stable pour le futur test e2e : jamais bruitées,
# pour que le test puisse s'appuyer sur des valeurs prévisibles.
NOTES_ANCRES_TEST = {"NOTE 7", "NOTE 8"}

# Zones "montant" hors NOTES_CONFIG (colonnes 1-indexées openpyxl)
BILAN_ZONE = ("BILAN", 11, 39, [4, 5, 6, 7, 11, 12])
RESULTAT_ZONE = ("RESULTAT", 9, 50, [5, 6])
TFT_ZONE = ("TFT", 11, 41, [8, 9])

# NOTE 34 : lignes 36/37 (0-based) = ratios de rentabilité, invariants par
# construction sous une mise à l'échelle uniforme (le facteur s'annule au
# numérateur/dénominateur) -> ne jamais les multiplier.
NOTE34_LIGNES_RATIO_0BASED = {36, 37}
NOTE34_COLS = [3, 4]  # colonnes C/D (0-based 2/3) -> 1-indexé 3/4

ABBREVIATIONS = [
    ("d'exploitation", "d'exploit."),
    ("Fournisseurs", "Fourn."),
    ("fournisseurs", "fourn."),
    ("Etablissements", "Etabl."),
    ("établissements", "établ."),
    ("Organismes", "Organ."),
    ("organismes", "organ."),
    ("Collectivités", "Collect."),
    ("financières", "financ."),
    ("financiers", "financ."),
    ("Provisions", "Provis."),
    ("provisions", "provis."),
]


def _strip_accents(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def _bruiter_libelle(texte, rng: Random) -> tuple[str, bool]:
    """Bruite un libellé (casse/accents/abréviation) façon export Perfecto,
    en restant reconnaissable par le fuzzy matcher (ratio >= 0.80, marge de
    sécurité au-dessus du seuil applicatif de 0.72).
    Retourne (texte_final, a_ete_modifie).
    """
    if not texte or not isinstance(texte, str) or len(texte.strip()) < 4:
        return texte, False

    original = texte
    candidat = texte
    choix = rng.random()

    if choix < 0.25:
        candidat = _strip_accents(candidat)
    elif choix < 0.5:
        for long_, court in ABBREVIATIONS:
            if long_ in candidat:
                candidat = candidat.replace(long_, court)
                break
    elif choix < 0.7:
        candidat = candidat.upper()
    elif choix < 0.85:
        candidat = candidat.strip().rstrip()  # espace de fin en moins : bruit fréquent Perfecto
    # sinon (15%) : on laisse le libellé tel quel

    if candidat == original:
        return original, False

    ratio = SequenceMatcher(None, original.lower(), candidat.lower()).ratio()
    if ratio < 0.80:
        return original, False
    return candidat, True


def _scale_cell(ws, row: int, col: int, factor: int, stats: dict) -> None:
    cell = ws.cell(row=row, column=col)
    v = cell.value
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        return
    cell.value = v * factor
    stats["montants_modifies"] += 1


def anonymiser() -> dict:
    if not SRC.exists():
        raise FileNotFoundError(f"Fichier source introuvable : {SRC}")

    wb = openpyxl.load_workbook(SRC, data_only=True)  # lecture des valeurs calculées mises en cache
    rng = Random(SEED)
    stats = {"montants_modifies": 0, "libelles_perturbes": 0, "notes_touchees": set()}

    # 1. Équilibre AVANT (feuille BILAN source : ACTIF net vs PASSIF net, ligne TOTAL GENERAL)
    ws_bilan = wb["BILAN"]
    actif_avant = ws_bilan.cell(row=39, column=6).value
    passif_avant = ws_bilan.cell(row=39, column=11).value

    # 2. Mise à l'échelle des montants — BILAN / RESULTAT / TFT
    for nom_feuille, row_debut, row_fin, cols in (BILAN_ZONE, RESULTAT_ZONE, TFT_ZONE):
        ws = wb[nom_feuille]
        for r in range(row_debut, row_fin + 1):
            for c in cols:
                _scale_cell(ws, r, c, SCALE, stats)

    # 3. NOTE 34 (mapping ligne par ligne, ratios exclus)
    ws_n34 = wb["NOTE 34"]
    for o_row_0, _d_row_1, _signe in NOTE34_MAP:
        if o_row_0 in NOTE34_LIGNES_RATIO_0BASED:
            continue
        for c in NOTE34_COLS:
            _scale_cell(ws_n34, o_row_0 + 1, c, SCALE, stats)

    # 4. NOTES_CONFIG : montants (N, N1) + bruit sur les libellés de tiers
    for cfg in NOTES_CONFIG:
        nom_o, _nom_d, o_col_lbl, o_col_N, o_col_N1, o_row_debut, *_rest = cfg
        if nom_o not in wb.sheetnames:
            continue
        ws = wb[nom_o]
        stats["notes_touchees"].add(nom_o)
        row_debut_1idx = o_row_debut + 1
        cols_montant = [c + 1 for c in (o_col_N, o_col_N1) if c is not None]
        col_lbl_1idx = o_col_lbl + 1

        for r in range(row_debut_1idx, ws.max_row + 1):
            for c in cols_montant:
                _scale_cell(ws, r, c, SCALE, stats)

            if nom_o in NOTES_ANCRES_TEST:
                continue  # libellés préservés tels quels pour servir d'ancre au test e2e

            cell_lbl = ws.cell(row=r, column=col_lbl_1idx)
            nouveau, modifie = _bruiter_libelle(cell_lbl.value, rng)
            if modifie:
                cell_lbl.value = nouveau
                stats["libelles_perturbes"] += 1

    # 5. Équilibre APRES
    actif_apres = ws_bilan.cell(row=39, column=6).value
    passif_apres = ws_bilan.cell(row=39, column=11).value

    DEST.parent.mkdir(parents=True, exist_ok=True)
    wb.save(DEST)

    return {
        "actif_avant": actif_avant,
        "passif_avant": passif_avant,
        "actif_apres": actif_apres,
        "passif_apres": passif_apres,
        **stats,
    }


def main() -> None:
    resultat = anonymiser()

    equilibre_avant = resultat["actif_avant"] == resultat["passif_avant"]
    equilibre_apres = resultat["actif_apres"] == resultat["passif_apres"]

    print(f"Source      : {SRC}")
    print(f"Destination : {DEST}")
    print(f"Facteur d'échelle (entier, exact) : x{SCALE}")
    print()
    print(f"Montants mis à l'échelle    : {resultat['montants_modifies']}")
    print(f"Libellés de tiers bruités   : {resultat['libelles_perturbes']}")
    print(f"Feuilles NOTE X traitées    : {len(resultat['notes_touchees'])}")
    print()
    print(f"Équilibre bilan AVANT : Actif={resultat['actif_avant']:,.0f}  "
          f"Passif={resultat['passif_avant']:,.0f}  -> {'OK' if equilibre_avant else 'DESEQUILIBRE'}")
    print(f"Équilibre bilan APRES : Actif={resultat['actif_apres']:,.0f}  "
          f"Passif={resultat['passif_apres']:,.0f}  -> {'OK' if equilibre_apres else 'DESEQUILIBRE'}")

    if not equilibre_apres:
        raise SystemExit("ERREUR : l'équilibre actif=passif n'est plus respecté après anonymisation.")


if __name__ == "__main__":
    main()
