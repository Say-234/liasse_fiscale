"""
Lecture découplée des états financiers OHADA sources (Perfecto, Sage,
export sur mesure) en objets typés `PosteComptable`.

La fonction de parsing (`lire_postes`) ne dépend que de listes Python —
aucun import openpyxl/COM n'est nécessaire pour la tester. Seule
`lire_classeur_ohada` touche à openpyxl, pour la lecture brute du
classeur source.

Sprint 3 (PLAN_PRODUCTION.md). Ce module porte la logique de
`detecter_en_tete_ohada()` / `construire_index()` vers une forme typée,
sans en changer le comportement. `easyOHADA.detecter_en_tete_ohada()` et
`easyOHADA.construire_index()` sont désormais de simples wrappers
délégant ici — plus de logique dupliquée pour ces deux fonctions.

Seule `normaliser()` reste dupliquée avec `easyOHADA.py`, de façon
permanente et volontaire : voir sa docstring ci-dessous pour la raison
(dette technique documentée, cf. PLAN_PRODUCTION.md).
"""
from __future__ import annotations

import unicodedata
from dataclasses import dataclass


def normaliser(texte) -> str:
    """Identique à `easyOHADA.normaliser()`. Duplication PERMANENTE et
    volontaire (pas une dette à résorber au prochain wrapper) : la règle
    d'architecture actée dans PLAN_PRODUCTION.md ("Décisions prises")
    est que `easyOHADA.py` importe depuis `src/`, jamais l'inverse —
    `ohada_reader.py` ne peut donc pas importer `normaliser` depuis
    `easyOHADA.py` sans import circulaire (easyOHADA importe déjà
    ohada_reader pour construire_index()/detecter_en_tete_ohada()) ni
    inversion de la règle de dépendance. Fonction pure de 8 lignes, sans
    dépendance, à faible risque de divergence — si elle change un jour,
    la modifier aux deux endroits (ou factoriser dans un futur module
    neutre du type `domain/normalisation.py`, hors scope Sprint 3)."""
    if texte is None:
        return ""
    s = str(texte).lower().strip()
    for ch in ['\n', '\r', '\xa0', '\t']:
        s = s.replace(ch, ' ')
    while '  ' in s:
        s = s.replace('  ', ' ')
    return s.strip()


def _val(rows: list, row_i: int, col_i: int | None, default=None):
    if col_i is None:
        return default
    try:
        v = rows[row_i][col_i]
        return v if v is not None else default
    except (IndexError, TypeError):
        return default


def _strip_accents(txt: str) -> str:
    return "".join(c for c in unicodedata.normalize('NFD', txt) if unicodedata.category(c) != 'Mn')


@dataclass(frozen=True)
class PosteComptable:
    """Une ligne comptable lue depuis une feuille OHADA source (BILAN,
    RESULTAT, TFT, ou une feuille NOTE X)."""
    feuille: str
    ligne: int                        # index 0-based dans la feuille source (traçabilité/diagnostic)
    ref: str | None                   # code SYSCOHADA normalisé (ex "AD") ; None si la feuille n'en porte pas
    libelle: str                      # libellé normalisé (normaliser())
    libelle_brut: str                 # libellé tel que lu, non normalisé (affichage/rapport)
    signe: str                        # '', '+', '-'... lu en colonne dédiée si fournie
    valeurs: dict                     # ex {"N": ..., "N1": ...} ou {"BRUT":...,"AMORT":...,"N":...,"N1":...}

    def __getitem__(self, cle: str):
        """Compatibilité avec l'ancien `entry[...]` (dict) produit par
        `easyOHADA.construire_index()` : 'ref', 'lbl', 'signe' + les clés
        de `valeurs`. Permet de réutiliser chercher_entry()/mapper_*()
        sans les modifier lors de l'intégration."""
        if cle == 'ref':
            return self.ref
        if cle == 'lbl':
            return self.libelle
        if cle == 'signe':
            return self.signe
        return self.valeurs.get(cle)


@dataclass(frozen=True)
class EnTeteDetectee:
    row_debut: int
    col_ref: int | None
    col_lbl: int
    col_N: int
    col_N1: int | None


def detecter_en_tete(rows: list, max_scan_rows: int = 20) -> EnTeteDetectee:
    """
    Analyse les premières lignes d'une feuille OHADA pour détecter
    automatiquement la structure des colonnes (REF, libellé, N, N-1) et
    la ligne de début des données. Port fidèle de
    `easyOHADA.detecter_en_tete_ohada()` — compatible Perfecto, Sage,
    export sur mesure.
    """
    defaut = EnTeteDetectee(row_debut=0, col_ref=None, col_lbl=0, col_N=1, col_N1=None)
    if not rows:
        return defaut

    for i in range(min(max_scan_rows, len(rows))):
        row_cells = rows[i]
        if not row_cells or not isinstance(row_cells, (list, tuple)):
            continue
        row_str_list = [_strip_accents(normaliser(cell)) for cell in row_cells]
        row_str = " ".join(row_str_list)

        if not any(kw in row_str for kw in
                   ("libelle", "intitule", "designation", "ref", "code", "net", "brut", "exercice", "solde", "montant")):
            continue

        col_ref = col_lbl = col_N = col_N1 = None
        for idx, c in enumerate(row_str_list):
            if not c:
                continue
            if col_ref is None and any(k == c or c.startswith(k) for k in ("ref", "code", "poste")):
                col_ref = idx
            elif col_lbl is None and any(k in c for k in ("libelle", "intitule", "designation", "compte")):
                col_lbl = idx
            elif col_N1 is None and any(k in c for k in ("n-1", "n - 1", "precedent", "ex n-1")):
                col_N1 = idx
            elif col_N is None and (any(k in c for k in ("net", "exercice n", "montant n", "solde n", "montant")) or c == "n"):
                col_N = idx

        if col_lbl is None and col_N is None:
            continue

        if col_lbl is None:
            col_lbl = 1 if col_ref == 0 else 0
        if col_N is None:
            col_N = col_lbl + 1

        return EnTeteDetectee(row_debut=i + 1, col_ref=col_ref, col_lbl=col_lbl, col_N=col_N, col_N1=col_N1)

    return defaut


def lire_postes(
    rows: list,
    *,
    feuille: str,
    col_ref: int | None = None,
    col_lbl: int | None = None,
    col_signe: int | None = None,
    col_valeurs: dict | None = None,
    row_debut: int | None = None,
    auto_detect: bool = False,
) -> list[PosteComptable]:
    """
    Transforme des lignes brutes (une feuille OHADA source) en liste de
    `PosteComptable` typés.

    `col_valeurs` associe un nom de colonne de valeur à son index, ex
    `{"N": 4, "N1": 5}` ou `{"BRUT": 3, "AMORT": 4, "N": 5, "N1": 6}`.

    Si `auto_detect` est True, ou si `row_debut`/`col_lbl`/`col_valeurs["N"]`
    ne sont pas fournis, complète via `detecter_en_tete()` — même
    stratégie de repli que `easyOHADA.construire_index()`.
    """
    col_valeurs = dict(col_valeurs) if col_valeurs else {}

    if auto_detect or row_debut is None or col_lbl is None or "N" not in col_valeurs:
        detection = detecter_en_tete(rows)
        if row_debut is None:
            row_debut = detection.row_debut
        if col_ref is None and detection.col_ref is not None:
            col_ref = detection.col_ref
        if col_lbl is None:
            col_lbl = detection.col_lbl
        if "N" not in col_valeurs:
            col_valeurs["N"] = detection.col_N
        if "N1" not in col_valeurs and detection.col_N1 is not None:
            col_valeurs["N1"] = detection.col_N1

    postes: list[PosteComptable] = []
    for i, row in enumerate(rows):
        if i < row_debut:
            continue
        ref = normaliser(_val(rows, i, col_ref)) if col_ref is not None else None
        libelle_brut = _val(rows, i, col_lbl)
        libelle = normaliser(libelle_brut)
        signe = str(_val(rows, i, col_signe) or '').strip() if col_signe is not None else ''
        valeurs = {cle: _val(rows, i, col) for cle, col in col_valeurs.items()}

        if not ref and not libelle:
            continue

        postes.append(PosteComptable(
            feuille=feuille,
            ligne=i,
            ref=ref or None,
            libelle=libelle,
            libelle_brut=str(libelle_brut) if libelle_brut is not None else "",
            signe=signe,
            valeurs=valeurs,
        ))

    return postes


def indexer_par_ref(postes: list[PosteComptable]) -> dict:
    """{ref_normalisé: poste} — exclut les réfs vides ou parasites
    (0, -, ref), même règle que `easyOHADA.construire_index()`."""
    return {p.ref: p for p in postes if p.ref and p.ref not in ('0', '-', 'ref')}


def indexer_par_libelle(postes: list[PosteComptable]) -> dict:
    """{libellé_normalisé: poste} — exclut les libellés trop courts
    (<= 2 caractères), même règle que `easyOHADA.construire_index()`."""
    return {p.libelle: p for p in postes if p.libelle and len(p.libelle) > 2}


def lire_classeur_ohada(chemin: str) -> dict:
    """Lecture openpyxl brute (read_only, data_only) → {feuille: [[valeurs...]]}.
    Port fidèle de `easyOHADA.lire_ohada()`."""
    from openpyxl import load_workbook

    wb = load_workbook(chemin, read_only=True, data_only=True)
    data = {}
    for name in wb.sheetnames:
        ws = wb[name]
        data[name] = [list(row) for row in ws.iter_rows(values_only=True)]
    wb.close()
    return data
