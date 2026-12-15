"""
Test bout-en-bout : import du jeu synthétique Perfecto-like vers le support
DGI, en s'appuyant sur les fichiers de démonstration du dépôt.

Nécessite Windows + Microsoft Excel installé : run_import() pilote Excel
via COM (pywin32), sans mock. C'est volontairement un vrai test e2e, pas
un test unitaire.
"""
import shutil
from pathlib import Path

import openpyxl
import pytest

from easyOHADA import run_import

REPO_ROOT = Path(__file__).resolve().parents[2]
SRC_OHADA = REPO_ROOT / "samples" / "demo_ohada_2025.xlsx"
DGI_TEMPLATE = REPO_ROOT / "samples" / "DGI-Etats-Financiers-BJ.xlsm"

pytestmark = pytest.mark.skipif(
    not SRC_OHADA.exists(),
    reason="jeu de démonstration synthétique absent, test ignoré",
)


def test_import_e2e_demo_synthetique(tmp_path):
    dgi_copie = tmp_path / "DGI-Etats-Financiers-BJ.xlsm"
    shutil.copy2(DGI_TEMPLATE, dgi_copie)
    path_out = tmp_path / "sortie.xlsm"

    resultat = run_import(
        path_ohada=str(SRC_OHADA),
        path_dgi=str(dgi_copie),
        path_out=str(path_out),
        infos={},
        faire_backup=False,
        faire_entreprise=False,
        faire_financier=True,
        log_fn=lambda *_a, **_k: None,
    )

    assert resultat["succes"] is True
    assert path_out.exists()

    wb = openpyxl.load_workbook(path_out, data_only=True)
    try:
        # Équilibre du bilan : Actif total net = Passif total net
        # (feuille BILAN, ligne 39 = TOTAL GENERAL — mêmes coordonnées que
        # verifier_coherence() dans easyOHADA.py)
        ws_bilan = wb["BILAN"]
        actif_total = ws_bilan.cell(row=39, column=8).value
        passif_total = ws_bilan.cell(row=39, column=13).value
        assert actif_total is not None and passif_total is not None
        assert actif_total == passif_total

        # NOTE 7 : libellé synthétique proche du libellé DGI, apparié en fuzzy.
        ws_note7 = wb["NOTE 7"]
        assert ws_note7.cell(row=9, column=5).value == 12_000_000

        ws_note14 = wb["NOTE 14"]
        assert ws_note14["F22"].value == 5_000_000
    finally:
        wb.close()
        if path_out.exists():
            path_out.unlink()
        if dgi_copie.exists():
            dgi_copie.unlink()
