from pathlib import Path

import pytest

from easyohada.infrastructure.ohada_reader import (
    PosteComptable,
    detecter_en_tete,
    indexer_par_libelle,
    indexer_par_ref,
    lire_classeur_ohada,
    lire_postes,
)

# ─────────────────────────────────────────────────────────────────────────
# detecter_en_tete — mêmes scénarios que test_sprint2_adaptabilite.py,
# pour garantir la parité de comportement avec detecter_en_tete_ohada().
# ─────────────────────────────────────────────────────────────────────────

def test_detecter_en_tete_perfecto():
    rows_perfecto = [
        ["ETATS FINANCIERS OHADA", None, None, None, None, None, None],
        ["ENTREPRISE ABC", None, None, None, None, None, None],
        [None, None, None, None, None, None, None],
        ["BILAN ACTIF", None, None, None, None, None, None],
        [None, None, None, None, None, None, None],
        [None, None, None, None, None, None, None],
        [None, None, None, None, None, None, None],
        ["REF", "LIBELLE", "NOTE", "BRUT", "AMORT", "NET", "NET N-1"],
        ["AD", "IMMOBILISATIONS INCORPORELLES", "NOTE 3", 100000, 20000, 80000, 75000],
    ]
    detected = detecter_en_tete(rows_perfecto)
    assert detected.row_debut == 8
    assert detected.col_ref == 0
    assert detected.col_lbl == 1
    assert detected.col_N == 5
    assert detected.col_N1 == 6


def test_detecter_en_tete_sage():
    rows_sage = [
        ["SAGE COMPTABILITE - COMPTE DE RESULTAT", None, None, None],
        [None, None, None, None],
        ["Code", "Intitulé du poste", "Exercice N", "Exercice N-1"],
        ["TA", "Ventes de marchandises", 1500000, 1200000],
    ]
    detected = detecter_en_tete(rows_sage)
    assert detected.row_debut == 3
    assert detected.col_ref == 0
    assert detected.col_lbl == 1
    assert detected.col_N == 2
    assert detected.col_N1 == 3


def test_detecter_en_tete_note_sans_ref():
    rows_note = [
        ["NOTE 5 : STOCKS", None, None],
        ["Intitulé des stocks", "Montant N", "Montant N-1"],
        ["Marchandises en cours", 500000, 450000],
    ]
    detected = detecter_en_tete(rows_note)
    assert detected.row_debut == 2
    assert detected.col_ref is None
    assert detected.col_lbl == 0
    assert detected.col_N == 1
    assert detected.col_N1 == 2


def test_detecter_en_tete_avec_parasite_code():
    rows_parasite = [
        ["Perfecto SARL", "", "", "", ""],
        ["Code postal : 01BP1234", "", "", "", ""],
        ["IFU : 3202012345678", "", "", "", ""],
        ["REF", "LIBELLE", "NET N", "NET N-1", ""],
        ["AD", "Immobilisations", "1500000", "1200000", ""],
    ]
    detected = detecter_en_tete(rows_parasite)
    assert detected.row_debut == 4
    assert detected.col_ref == 0
    assert detected.col_lbl == 1
    assert detected.col_N == 2
    assert detected.col_N1 == 3


# ─────────────────────────────────────────────────────────────────────────
# lire_postes / indexer_par_ref / indexer_par_libelle
# ─────────────────────────────────────────────────────────────────────────

def test_lire_postes_auto_detect_sage():
    """Équivalent de test_construire_index_auto_detect, sur la nouvelle API."""
    rows_sage = [
        ["SAGE COMPTABILITE - COMPTE DE RESULTAT", None, None, None],
        [None, None, None, None],
        ["Code", "Intitulé du poste", "Exercice N", "Exercice N-1"],
        ["TA", "Ventes de marchandises", 1500000, 1200000],
    ]
    postes = lire_postes(rows_sage, feuille="RESULTAT", auto_detect=True)
    idx_ref = indexer_par_ref(postes)

    assert "ta" in idx_ref
    assert idx_ref["ta"]["N"] == 1500000
    assert idx_ref["ta"]["N1"] == 1200000


def test_lire_postes_colonnes_explicites_bilan():
    """Cas BILAN : BRUT/AMORT/N/N1 explicites, comme mapper_bilan()."""
    rows = [
        ["REF", "ACTIF", "NOTE", "BRUT", "AMORT", "NET", "NET N-1"],
        ["AD", "IMMOBILISATIONS INCORPORELLES", 3, 100000, 20000, 80000, 75000],
        ["AE", "Frais de développement", None, 0, 0, 0, 0],
    ]
    postes = lire_postes(
        rows, feuille="BILAN",
        col_ref=0, col_lbl=1, col_valeurs={"BRUT": 3, "AMORT": 4, "N": 5, "N1": 6},
        row_debut=1,
    )
    assert len(postes) == 2
    ad = postes[0]
    assert ad.ref == "ad"
    assert ad.libelle == "immobilisations incorporelles"
    assert ad.libelle_brut == "IMMOBILISATIONS INCORPORELLES"
    assert ad.valeurs == {"BRUT": 100000, "AMORT": 20000, "N": 80000, "N1": 75000}
    # Compatibilité dict-like (utilisée par chercher_entry/mapper_*)
    assert ad["N"] == 80000
    assert ad["N1"] == 75000
    assert ad["ref"] == "ad"
    assert ad["lbl"] == "immobilisations incorporelles"


def test_lire_postes_lignes_vides_ignorees():
    rows = [
        ["Code", "Libellé", "N", "N1"],
        [None, None, None, None],
        ["TA", "Ventes", 100, 50],
        ["  ", "", None, None],
    ]
    postes = lire_postes(rows, feuille="RESULTAT", auto_detect=True)
    assert len(postes) == 1
    assert postes[0].ref == "ta"


def test_lire_postes_sans_colonne_ref_note():
    """Feuille NOTE X : pas de colonne REF (comme NOTES_CONFIG)."""
    rows = [
        ["Libellés", "31/12/2025", "31/12/2024"],
        ["Clients (hors réserves de propriété Groupe)", 31012624, 41354389],
    ]
    postes = lire_postes(
        rows, feuille="NOTE 7",
        col_lbl=0, col_valeurs={"N": 1, "N1": 2}, row_debut=1,
    )
    assert len(postes) == 1
    p = postes[0]
    assert p.ref is None
    assert p["ref"] is None
    assert p.libelle == "clients (hors reserves de propriete groupe)" or "clients" in p.libelle
    assert p.valeurs["N"] == 31012624


def test_indexer_par_ref_exclut_refs_parasites():
    postes = [
        PosteComptable(feuille="X", ligne=0, ref="0", libelle="a", libelle_brut="A", signe="", valeurs={}),
        PosteComptable(feuille="X", ligne=1, ref="-", libelle="b", libelle_brut="B", signe="", valeurs={}),
        PosteComptable(feuille="X", ligne=2, ref="ref", libelle="c", libelle_brut="C", signe="", valeurs={}),
        PosteComptable(feuille="X", ligne=3, ref="ta", libelle="d", libelle_brut="D", signe="", valeurs={}),
    ]
    idx = indexer_par_ref(postes)
    assert list(idx.keys()) == ["ta"]


def test_indexer_par_libelle_exclut_libelles_courts():
    postes = [
        PosteComptable(feuille="X", ligne=0, ref=None, libelle="ab", libelle_brut="AB", signe="", valeurs={}),
        PosteComptable(feuille="X", ligne=1, ref=None, libelle="clients", libelle_brut="Clients", signe="", valeurs={}),
    ]
    idx = indexer_par_libelle(postes)
    assert list(idx.keys()) == ["clients"]


def test_poste_comptable_getitem_valeur_absente_retourne_none():
    p = PosteComptable(feuille="X", ligne=0, ref="ad", libelle="x", libelle_brut="X", signe="", valeurs={"N": 10})
    assert p["N"] == 10
    assert p["N1"] is None
    assert p["signe"] == ""


# ─────────────────────────────────────────────────────────────────────────
# lire_classeur_ohada — seul test touchant à un vrai fichier ; ignoré si
# la fixture réelle est absente (même convention que test_e2e_perfecto.py).
# ─────────────────────────────────────────────────────────────────────────

SRC_OHADA = Path(__file__).resolve().parents[2] / "samples" / "OHADAr HF 2025.xlsx"


@pytest.mark.skipif(not SRC_OHADA.exists(), reason="fixture réelle absente, test ignoré")
def test_lire_classeur_ohada_sur_fichier_reel():
    data = lire_classeur_ohada(str(SRC_OHADA))
    assert "BILAN" in data
    assert "NOTE 7" in data
    assert len(data["BILAN"]) > 10
