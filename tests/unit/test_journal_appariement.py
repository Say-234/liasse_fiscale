from difflib import SequenceMatcher
from unittest.mock import MagicMock

from easyOHADA import chercher_entry, construire_index, copier_feuille_generique
from easyohada.domain.controles import Appariement


# ─────────────────────────────────────────────────────────────────────────
# chercher_entry() — triplet (entry, methode, score)
# ─────────────────────────────────────────────────────────────────────────

def test_chercher_entry_ref_exact_score_none():
    idx_ref, idx_lbl = construire_index(
        [["TA", "Ventes de marchandises", None, 100, 50]],
        col_ref=0, col_lbl=1, col_N=3, col_N1=4, row_debut=0,
    )
    entry, methode, score = chercher_entry("ta", "autre libelle", idx_ref, idx_lbl)

    assert entry is not None
    assert methode == "ref"
    assert score is None


def test_chercher_entry_libelle_exact_score_none():
    idx_ref, idx_lbl = construire_index(
        [["", "Ventes de marchandises", None, 100, 50]],
        col_ref=0, col_lbl=1, col_N=3, col_N1=4, row_debut=0,
    )
    lbl = "ventes de marchandises"
    entry, methode, score = chercher_entry(None, lbl, idx_ref, idx_lbl)

    assert entry is not None
    assert methode == "exact"
    assert score is None


def test_chercher_entry_fuzzy_score_correct():
    """Cas réaliste (vu sur le vrai fichier NOTE 7) : le libellé source
    diffère légèrement du libellé DGI ('et' en plus)."""
    lbl_source = "clients (hors reserves de propriete groupe)"
    lbl_dgi = "clients (hors reserves de propriete et groupe)"
    idx_ref, idx_lbl = construire_index(
        [["", lbl_source, None, 31012624, 41354389]],
        col_ref=0, col_lbl=1, col_N=3, col_N1=4, row_debut=0,
    )

    entry, methode, score = chercher_entry(None, lbl_dgi, idx_ref, idx_lbl)

    assert entry is not None
    assert methode == "fuzzy"
    score_attendu = SequenceMatcher(None, lbl_dgi, lbl_source).ratio()
    assert score == score_attendu
    assert score >= 0.72  # sinon aucun match n'aurait été retourné


def test_chercher_entry_aucun_match_triplet_none():
    idx_ref, idx_lbl = construire_index([["", "une ligne totalement differente", None, 1, 2]], auto_detect=True)
    entry, methode, score = chercher_entry("xx", "rien a voir ici du tout", idx_ref, idx_lbl)

    assert entry is None
    assert methode is None
    assert score is None


# ─────────────────────────────────────────────────────────────────────────
# copier_feuille_generique(..., journal_appariement=...)
# ─────────────────────────────────────────────────────────────────────────

def _cells_mock_factory(valeurs_par_col):
    """valeurs_par_col : {col_1indexed: valeur} pour la ligne DGI unique
    utilisée par ces tests (UsedRange.Rows.Count = 1)."""
    def cells_mock(row, col):
        cell = MagicMock()
        cell.Value = valeurs_par_col.get(col)
        return cell
    return cells_mock


def test_journal_recoit_une_entree_sur_match_exact():
    mock_ws = MagicMock()
    mock_ws.UsedRange.Rows.Count = 1
    mock_ws.Cells.side_effect = _cells_mock_factory({1: "TA", 2: "Ventes de marchandises"})

    journal = []
    copier_feuille_generique(
        rows_ohada=[["TA", "Ventes de marchandises", None, 1500000, 1200000]],
        ws_dgi_com=mock_ws,
        o_col_ref=0, o_col_lbl=1, o_col_signe=None, o_col_N=3, o_col_N1=4, o_row_debut=0,
        d_col_ref=0, d_col_lbl=1, d_col_signe=None, d_col_N=2, d_col_N1=None, d_row_debut=0,
        log_fn=lambda *a, **k: None, nom_feuille="RESULTAT",
        journal_appariement=journal,
    )

    assert len(journal) == 1
    a = journal[0]
    assert isinstance(a, Appariement)
    assert a.feuille_dgi == "RESULTAT"
    assert a.ligne_dgi == 1
    assert a.ref_dgi == "ta"
    assert a.methode == "ref"
    assert a.score is None
    assert a.valeur_N == 1500000
    assert a.valeur_N1 == 1200000


def test_journal_recoit_methode_fuzzy_et_score():
    lbl_source = "clients hors reserves de propriete groupe"
    lbl_dgi = "clients hors reserves de propriete et groupe"
    mock_ws = MagicMock()
    mock_ws.UsedRange.Rows.Count = 1
    mock_ws.Cells.side_effect = _cells_mock_factory({1: None, 2: lbl_dgi})

    journal = []
    copier_feuille_generique(
        rows_ohada=[[None, lbl_source, None, 31012624, 41354389]],
        ws_dgi_com=mock_ws,
        o_col_ref=None, o_col_lbl=1, o_col_signe=None, o_col_N=3, o_col_N1=4, o_row_debut=0,
        d_col_ref=None, d_col_lbl=1, d_col_signe=None, d_col_N=2, d_col_N1=None, d_row_debut=0,
        log_fn=lambda *a, **k: None, nom_feuille="NOTE 7",
        journal_appariement=journal,
    )

    assert len(journal) == 1
    a = journal[0]
    assert a.methode == "fuzzy"
    assert a.score is not None
    assert 0.72 <= a.score < 1.0
    assert a.libelle_source_ohada == lbl_source


def test_journal_appariement_none_defaut_ne_change_rien():
    """Non-régression : sans journal_appariement (défaut None), le
    comportement (écritures, compteurs) est strictement identique à
    avant Phase 2."""
    mock_ws = MagicMock()
    mock_ws.UsedRange.Rows.Count = 1
    mock_ws.Cells.side_effect = _cells_mock_factory({1: "TA", 2: "Ventes de marchandises"})

    log_calls = []
    copier_feuille_generique(
        rows_ohada=[["TA", "Ventes de marchandises", None, 1500000, 1200000]],
        ws_dgi_com=mock_ws,
        o_col_ref=0, o_col_lbl=1, o_col_signe=None, o_col_N=3, o_col_N1=4, o_row_debut=0,
        d_col_ref=0, d_col_lbl=1, d_col_signe=None, d_col_N=2, d_col_N1=None, d_row_debut=0,
        log_fn=log_calls.append, nom_feuille="RESULTAT",
        # journal_appariement non fourni
    )

    assert any("1 lignes copiées, 0 non trouvées" in c for c in log_calls)


def test_journal_absent_pas_alimente_si_non_fourni():
    """Un journal existant ailleurs n'est pas modifié si on n'appelle pas
    copier_feuille_generique avec ce paramètre — vérifie juste l'absence
    de crash / effet de bord quand journal_appariement=None explicite."""
    mock_ws = MagicMock()
    mock_ws.UsedRange.Rows.Count = 1
    mock_ws.Cells.side_effect = _cells_mock_factory({1: "TA", 2: "Ventes de marchandises"})

    # Ne doit pas lever, même sans journal
    copier_feuille_generique(
        rows_ohada=[["TA", "Ventes de marchandises", None, 1500000, 1200000]],
        ws_dgi_com=mock_ws,
        o_col_ref=0, o_col_lbl=1, o_col_signe=None, o_col_N=3, o_col_N1=4, o_row_debut=0,
        d_col_ref=0, d_col_lbl=1, d_col_signe=None, d_col_N=2, d_col_N1=None, d_row_debut=0,
        log_fn=lambda *a, **k: None, nom_feuille="RESULTAT",
        journal_appariement=None,
    )
