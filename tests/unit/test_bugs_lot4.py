import pytest
from unittest.mock import MagicMock, patch
from easyOHADA import ecrire_cellule, appliquer_signe, run_import, copier_feuille_generique
from easyohada.infrastructure.dgi_schema import SchemaDGI, TableauDGI, ChampDGI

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

def test_B1_schema_max_row_borne_boucle():
    """
    CORRECTIF B1 : Quand un max_row (ex: 30) est fourni, copier_feuille_generique
    ne parcourt les lignes que jusqu'à max_row, ignorant UsedRange.
    """
    mock_ws = MagicMock()
    mock_ws.UsedRange.Rows.Count = 5000  # pollué
    mock_ws.Cells.return_value.Value = None

    log_calls = []
    def mock_log(msg): log_calls.append(msg)

    MAX_ROW = 30
    D_ROW_DEBUT = 10

    copier_feuille_generique(
        rows_ohada=[], ws_dgi_com=mock_ws,
        o_col_ref=0, o_col_lbl=1, o_col_signe=None, o_col_N=2, o_col_N1=None, o_row_debut=0,
        d_col_ref=0, d_col_lbl=1, d_col_signe=None, d_col_N=2, d_col_N1=None, d_row_debut=D_ROW_DEBUT,
        log_fn=mock_log, nom_feuille="TEST",
        max_row=MAX_ROW
    )

    # 20 lignes (11 à 30) * 2 calls (ref_dgi + lbl_dgi) = 40 appels
    lignes = MAX_ROW - D_ROW_DEBUT
    assert mock_ws.Cells.call_count == lignes * 2
    for call_args in mock_ws.Cells.call_args_list:
        row_arg = call_args[0][0]
        assert row_arg <= MAX_ROW, f"Ligne {row_arg} dépasse max_row={MAX_ROW}"


def test_B1_fallback_used_range_si_schema_none():
    """
    REPLI B1 : Si max_row n'est pas fourni (None), repli sur UsedRange.Rows.Count.
    """
    mock_ws = MagicMock()
    mock_ws.UsedRange.Rows.Count = 50
    mock_ws.Cells.return_value.Value = None

    log_calls = []
    def mock_log(msg): log_calls.append(msg)

    copier_feuille_generique(
        rows_ohada=[], ws_dgi_com=mock_ws,
        o_col_ref=0, o_col_lbl=1, o_col_signe=None, o_col_N=2, o_col_N1=None, o_row_debut=0,
        d_col_ref=0, d_col_lbl=1, d_col_signe=None, d_col_N=2, d_col_N1=None, d_row_debut=0,
        log_fn=mock_log, nom_feuille="TEST"
    )

    assert mock_ws.Cells.call_count == 50 * 2


def test_B1_used_range_bounds_repro():
    """
    REPRODUCTION B1 : Si max_row est omis, UsedRange pollué à 5000 génère > 9000 appels.
    """
    mock_ws = MagicMock()
    mock_ws.UsedRange.Rows.Count = 5000
    mock_ws.Cells.return_value.Value = None

    log_calls = []
    def mock_log(msg): log_calls.append(msg)

    copier_feuille_generique(
        rows_ohada=[], ws_dgi_com=mock_ws,
        o_col_ref=0, o_col_lbl=1, o_col_signe=None, o_col_N=2, o_col_N1=None, o_row_debut=0,
        d_col_ref=0, d_col_lbl=1, d_col_signe=None, d_col_N=2, d_col_N1=None, d_row_debut=10,
        log_fn=mock_log, nom_feuille="TEST"
    )

    assert mock_ws.Cells.call_count >= 9980


def _champ(cellule_reelle=None, cellule_declare=None):
    return ChampDGI(
        code_tableau="T", code_ligne="L", ref_syscohada=None,
        libelle_ligne="", libelle_colonne="NET", code_champ="C",
        onglet_declare="NOTE", cellule_declare=cellule_declare,
        onglet_reel="NOTE", cellule_reelle=cellule_reelle,
    )

def _tableau(onglet, derniere_cellule, champs):
    return TableauDGI(
        code="T", titre="", type_="Fixe", onglet=onglet,
        premiere_cellule="A1", derniere_cellule=derniere_cellule,
        champs=tuple(champs),
    )

def test_B1_obtenir_max_row_onglet():
    """
    Vérifie la fonction obtenir_max_row_onglet sur un vrai SchemaDGI (schéma
    LOT-1 par attributs, pas un dict JSON brut).
    """
    from easyOHADA import obtenir_max_row_onglet

    assert obtenir_max_row_onglet(None, "NOTE 1") is None
    assert obtenir_max_row_onglet({}, "NOTE 1") is None

    schema = SchemaDGI(tableaux=[
        _tableau("NOTE 1", "C45", [_champ(cellule_reelle="A10")]),
        _tableau("NOTE 2", None, [
            _champ(cellule_reelle="B15", cellule_declare="B12"),
            _champ(cellule_reelle="B22", cellule_declare="B20"),
        ]),
    ])
    assert obtenir_max_row_onglet(schema, "NOTE 1") == 45
    assert obtenir_max_row_onglet(schema, "NOTE 2") == 22
    assert obtenir_max_row_onglet(schema, "NOTE INEXISTANTE") is None


# --- B3 : Exceptions silencieuses ---

def test_B3_silent_exception_repro():
    """
    VÉRIFICATION : Vérifie que ecrire_cellule capture les exceptions et les loggue via log_fn.
    """
    mock_ws = MagicMock()
    mock_ws.Cells.side_effect = Exception("COM Error: Access Denied")
    
    log_calls = []
    def mock_log(msg):
        log_calls.append(msg)
        
    ecrire_cellule(mock_ws, 1, 1, 12500, log_fn=mock_log)
    
    assert len(log_calls) == 1
    assert "Erreur d'écriture cellule (Ligne: 1, Colonne: 1) : COM Error: Access Denied" in log_calls[0]

def test_B3_propagation_via_copier_feuille():
    """
    VÉRIFICATION : Vérifie que log_fn est bien propagée à ecrire_cellule 
    dans copier_feuille_generique et que l'exception d'écriture est logguée.
    """
    mock_ws = MagicMock()
    mock_ws.UsedRange.Rows.Count = 1
    
    def cells_mock(row, col):
        if col == 3:  # Colonne d'écriture (d_col_N + 1)
            raise Exception("COM Write Error")
        cell = MagicMock()
        if col == 1:  # d_col_ref + 1
            cell.Value = "REF1"
        elif col == 2:  # d_col_lbl + 1
            cell.Value = "LBL1"
        return cell
        
    mock_ws.Cells.side_effect = cells_mock
    
    log_calls = []
    def mock_log(msg):
        log_calls.append(msg)
        
    copier_feuille_generique(
        rows_ohada=[["REF1", "LBL1", None, 1500, None]],
        ws_dgi_com=mock_ws,
        o_col_ref=0, o_col_lbl=1, o_col_signe=None, o_col_N=3, o_col_N1=None, o_row_debut=0,
        d_col_ref=0, d_col_lbl=1, d_col_signe=None, d_col_N=2, d_col_N1=None, d_row_debut=0,
        log_fn=mock_log, nom_feuille="TEST"
    )
    
    assert any("Erreur d'écriture cellule (Ligne: 1, Colonne: 3) : COM Write Error" in c for c in log_calls)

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
    CORRECTIF B7 : Si Quit() échoue, une tentative de terminaison forcée via PID a lieu.
    """
    with patch("win32com.client.DispatchEx") as mock_dispatch:
        mock_xl = MagicMock()
        mock_xl.Hwnd = 12345
        mock_dispatch.return_value = mock_xl
        
        # On simule un échec de Quit() (ex: Excel bloqué)
        mock_xl.Quit.side_effect = Exception("Excel cannot quit now")
        
        fake_sheet = [[0.0] * 15 for _ in range(60)]
        mock_ohada = {"BILAN": fake_sheet, "RESULTAT": fake_sheet, "TFT": fake_sheet}

        log_calls = []
        def mock_log(msg):
            log_calls.append(msg)
        
        with patch("easyOHADA.lire_ohada", return_value=mock_ohada), \
             patch("win32process.GetWindowThreadProcessId", return_value=(0, 9999)), \
             patch("win32api.OpenProcess") as mock_open_proc, \
             patch("win32api.TerminateProcess") as mock_term_proc, \
             patch("win32api.CloseHandle"):

            run_import("f.xlsx", "f.xlsm", "out.xlsm", {}, False, False, False, log_fn=mock_log)
        
        assert mock_xl.Quit.call_count == 1
        assert any("[B7] Tentative de terminaison forcée du processus Excel (PID 9999)" in msg for msg in log_calls)
        assert mock_open_proc.called
        assert mock_term_proc.called

def test_B7_C_saveas_failure_does_not_call_save():
    """
    CORRECTIF B7 : Si SaveAs échoue, wb.Save() ne doit JAMAIS être appelé.
    (Empêche d'écraser le fichier modèle source).
    """
    with patch("win32com.client.DispatchEx") as mock_dispatch:
        mock_xl = MagicMock()
        mock_wb = MagicMock()
        mock_xl.Workbooks.Open.return_value = mock_wb
        mock_dispatch.return_value = mock_xl

        # Simuler un échec de SaveAs
        mock_wb.SaveAs.side_effect = Exception("SaveAs failed: Permission denied")

        fake_sheet = [[0.0] * 15 for _ in range(60)]
        mock_ohada = {"BILAN": fake_sheet, "RESULTAT": fake_sheet, "TFT": fake_sheet}

        log_calls = []
        def mock_log(msg):
            log_calls.append(msg)

        with patch("easyOHADA.lire_ohada", return_value=mock_ohada):
            run_import("f.xlsx", "f.xlsm", "out.xlsm", {}, False, False, False, log_fn=mock_log)

        # Assertion négative : wb.Save() ne doit JAMAIS être appelé
        mock_wb.Save.assert_not_called()
        # wb.Close(False) doit avoir été appelé
        mock_wb.Close.assert_called_once_with(False)
        # Vérification des messages de log
        assert any("ÉCHEC DE LA SAUVEGARDE" in msg for msg in log_calls)
        assert any("Le fichier de sortie n'a PAS été créé" in msg for msg in log_calls)


def test_run_import_retourne_echec_si_saveas_echoue():
    """
    NOUVEAU (Sprint 2 - IHM) : si SaveAs échoue, run_import() doit retourner
    un statut exploitable par l'IHM ({'succes': False, 'message': ...}) au lieu
    de se terminer silencieusement comme si tout allait bien — c'est ce statut
    qui permet à l'IHM d'afficher une erreur bloquante pour une écriture
    impossible, sans changer le comportement B7 existant (pas d'exception levée,
    wb.Close(False) toujours appelé).
    """
    with patch("win32com.client.DispatchEx") as mock_dispatch:
        mock_xl = MagicMock()
        mock_wb = MagicMock()
        mock_xl.Workbooks.Open.return_value = mock_wb
        mock_dispatch.return_value = mock_xl

        mock_wb.SaveAs.side_effect = Exception("Permission denied")

        fake_sheet = [[0.0] * 15 for _ in range(60)]
        mock_ohada = {"BILAN": fake_sheet, "RESULTAT": fake_sheet, "TFT": fake_sheet}

        with patch("easyOHADA.lire_ohada", return_value=mock_ohada):
            resultat = run_import(
                "f.xlsx", "f.xlsm", "out.xlsm", {}, False, False, False,
                log_fn=lambda m: None,
            )

        assert resultat['succes'] is False
        assert "Permission denied" in resultat['message']


def test_run_import_retourne_succes_si_tout_ok():
    """
    NOUVEAU (Sprint 2 - IHM) : si SaveAs réussit, run_import() retourne
    {'succes': True, 'message': None} — c'est ce que l'IHM utilise pour
    afficher le message de succès et alimenter l'historique.
    """
    with patch("win32com.client.DispatchEx") as mock_dispatch:
        mock_xl = MagicMock()
        mock_wb = MagicMock()
        mock_xl.Workbooks.Open.return_value = mock_wb
        mock_dispatch.return_value = mock_xl

        fake_sheet = [[0.0] * 15 for _ in range(60)]
        mock_ohada = {"BILAN": fake_sheet, "RESULTAT": fake_sheet, "TFT": fake_sheet}

        with patch("easyOHADA.lire_ohada", return_value=mock_ohada):
            resultat = run_import(
                "f.xlsx", "f.xlsm", "out.xlsm", {}, False, False, False,
                log_fn=lambda m: None,
            )

        assert resultat == {'succes': True, 'message': None}


# --- B2 : Condition d'écriture des notes ---

def test_B2_notes_non_ecrites_si_pas_financier():
    """
    VÉRIFICATION B2 : Quand faire_financier est False, mapper_toutes_notes ne doit pas être appelé.
    """
    with patch("win32com.client.DispatchEx") as mock_dispatch:
        mock_xl = MagicMock()
        mock_dispatch.return_value = mock_xl
        fake_sheet = [[0.0] * 15 for _ in range(60)]
        mock_ohada = {"BILAN": fake_sheet, "RESULTAT": fake_sheet, "TFT": fake_sheet}

        with patch("easyOHADA.lire_ohada", return_value=mock_ohada), \
             patch("easyOHADA.mapper_toutes_notes") as mock_notes:
            # faire_backup=False, faire_entreprise=True, faire_financier=False
            run_import("f.xlsx", "f.xlsm", "out.xlsm", {}, False, True, False)

            # mapper_toutes_notes ne doit pas être appelé
            mock_notes.assert_not_called()

