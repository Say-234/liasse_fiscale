import pytest
from unittest.mock import MagicMock, patch
from easyOHADA import ecrire_cellule, appliquer_signe, run_import, copier_feuille_generique

# --- B4 : Non-régression (0 doit être ignoré pour protéger les ratios) ---

def test_B4_zero_protection():
    """
    NON-RÉGRESSION : Vérifie que la valeur 0 est transformée en None/ignorée.
    RAISON : L'écriture d'un 0 littéral casse les ratios (0/0) dans le support 
    DGI et bloque la génération du XML final.
    """
    assert appliquer_signe(0, "", "", "") is None
    
    mock_ws = MagicMock()
    ecrire_cellule(mock_ws, 1, 1, 0)
    mock_ws.Cells.assert_not_called()

# --- B1 : Bornes de lecture (UsedRange) ---

def test_B1_used_range_bounds_repro():
    """
    REPRODUCTION : Vérifie que le code parcourt inutilement 5000 lignes si UsedRange est pollué.
    """
    mock_ws = MagicMock()
    # Simulation d'un UsedRange Excel "sale" à 5000 lignes
    mock_ws.UsedRange.Rows.Count = 5000
    mock_ws.Cells.return_value.Value = None
    
    log_calls = []
    def mock_log(msg): log_calls.append(msg)
    
    # On simule un appel avec une feuille OHADA vide
    copier_feuille_generique(
        rows_ohada=[], ws_dgi_com=mock_ws,
        o_col_ref=0, o_col_lbl=1, o_col_signe=None, o_col_N=2, o_col_N1=None, o_row_debut=0,
        d_col_ref=0, d_col_lbl=1, d_col_signe=None, d_col_N=2, d_col_N1=None, d_row_debut=10,
        log_fn=mock_log, nom_feuille="TEST"
    )
    
    # ASSERTION REPRODUCTION : 
    # Cells est appelé pour scanner inutilement les 4990 lignes restantes du UsedRange.
    # d_row_debut=10, donc on commence à 11 jusqu'à 5000 inclus = 4990 itérations.
    # Chaque itération appelle Cells 2 fois (ref_dgi et lbl_dgi).
    assert mock_ws.Cells.call_count >= 9980

# --- B3 : Exceptions silencieuses ---

def test_B3_silent_exception_repro():
    """
    REPRODUCTION : Vérifie que ecrire_cellule avale les exceptions sans aucun signal.
    """
    mock_ws = MagicMock()
    mock_ws.Cells.side_effect = Exception("COM Error: Access Denied")
    
    with patch("builtins.print") as mock_print:
        # Actuel : ne lève rien malgré l'erreur COM
        ecrire_cellule(mock_ws, 1, 1, 12500)
        # Actuel : ne loggue rien (bug B3 confirmé)
        mock_print.assert_not_called()

# --- B7 : Processus Excel Fantômes ---

def test_B7_A_excel_cleanup_standard_works():
    """
    VÉRIFICATION : Le try/finally actuel doit appeler Quit() 
    si un crash survient après DispatchEx.
    """
    with patch("win32com.client.DispatchEx") as mock_dispatch:
        mock_xl = MagicMock()
        mock_dispatch.return_value = mock_xl
        
        with patch("easyOHADA.lire_ohada", return_value={"BILAN": [], "RESULTAT": [], "TFT": []}):
            with patch("easyOHADA.mapper_bilan", side_effect=RuntimeError("Finance Crash")):
                with pytest.raises(RuntimeError):
                    # faire_financier=True pour passer par mapper_bilan
                    run_import("f.xlsx", "f.xlsm", "out.xlsm", {}, False, False, True)
        
        assert mock_xl.Quit.call_count == 1

def test_B7_B_excel_quit_failure_repro():
    """
    REPRODUCTION : Si Quit() lui-même échoue, aucune fermeture forcée n'est tentée.
    """
    with patch("win32com.client.DispatchEx") as mock_dispatch:
        mock_xl = MagicMock()
        mock_dispatch.return_value = mock_xl
        
        # On simule un échec de Quit() (ex: Excel bloqué)
        mock_xl.Quit.side_effect = Exception("Excel cannot quit now")
        
        # Mock réaliste pour éviter TypeError dans verifier_coherence
        fake_sheet = [[0.0] * 15 for _ in range(60)]
        mock_ohada = {"BILAN": fake_sheet, "RESULTAT": fake_sheet, "TFT": fake_sheet}
        
        with patch("easyOHADA.lire_ohada", return_value=mock_ohada):
            # Appel sans crash pour arriver proprement au finally
            run_import("f.xlsx", "f.xlsm", "out.xlsm", {}, False, False, False)
        
        assert mock_xl.Quit.call_count == 1
        # Bug B7 confirmé : Quit a échoué mais le code n'a pas tenté de fermeture forcée.
