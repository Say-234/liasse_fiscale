import pytest
from easyOHADA import detecter_en_tete_ohada, construire_index

def test_detecter_en_tete_perfecto():
    """Vérifie la détection d'en-tête sur un format type Perfecto (L8)."""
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
    detected = detecter_en_tete_ohada(rows_perfecto)
    assert detected['row_debut'] == 8
    assert detected['col_ref'] == 0
    assert detected['col_lbl'] == 1
    assert detected['col_N'] == 5
    assert detected['col_N1'] == 6

def test_detecter_en_tete_sage():
    """Vérifie la détection d'en-tête sur un format type Sage (L3)."""
    rows_sage = [
        ["SAGE COMPTABILITE - COMPTE DE RESULTAT", None, None, None],
        [None, None, None, None],
        ["Code", "Intitulé du poste", "Exercice N", "Exercice N-1"],
        ["TA", "Ventes de marchandises", 1500000, 1200000],
    ]
    detected = detecter_en_tete_ohada(rows_sage)
    assert detected['row_debut'] == 3
    assert detected['col_ref'] == 0
    assert detected['col_lbl'] == 1
    assert detected['col_N'] == 2
    assert detected['col_N1'] == 3

def test_detecter_en_tete_note_sans_ref():
    """Vérifie la détection sur une note sans colonne REF."""
    rows_note = [
        ["NOTE 5 : STOCKS", None, None],
        ["Intitulé des stocks", "Montant N", "Montant N-1"],
        ["Marchandises en cours", 500000, 450000],
    ]
    detected = detecter_en_tete_ohada(rows_note)
    assert detected['row_debut'] == 2
    assert detected['col_ref'] is None
    assert detected['col_lbl'] == 0
    assert detected['col_N'] == 1
    assert detected['col_N1'] == 2

def test_construire_index_auto_detect():
    """Vérifie que construire_index utilise auto-détection lorsque col_lbl et col_N ne sont pas spécifiés."""
    rows_sage = [
        ["SAGE COMPTABILITE - COMPTE DE RESULTAT", None, None, None],
        [None, None, None, None],
        ["Code", "Intitulé du poste", "Exercice N", "Exercice N-1"],
        ["TA", "Ventes de marchandises", 1500000, 1200000],
    ]
    idx_ref, idx_lbl = construire_index(rows_sage, auto_detect=True)
    assert "ta" in idx_ref
    assert idx_ref["ta"]["N"] == 1500000
    assert idx_ref["ta"]["N1"] == 1200000

def test_detecter_en_tete_avec_parasite_code():
    """Vérifie que la détection ignore les lignes d'en-tête entreprise (ex: Code postal) et trouve la vraie ligne d'en-tête."""
    rows_parasite = [
        ["Perfecto SARL", "", "", "", ""],
        ["Code postal : 01BP1234", "", "", "", ""],
        ["IFU : 3202012345678", "", "", "", ""],
        ["REF", "LIBELLE", "NET N", "NET N-1", ""],
        ["AD", "Immobilisations", "1500000", "1200000", ""],
    ]
    detected = detecter_en_tete_ohada(rows_parasite)
    assert detected['row_debut'] == 4
    assert detected['col_ref'] == 0
    assert detected['col_lbl'] == 1
    assert detected['col_N'] == 2
    assert detected['col_N1'] == 3

