"""
Test bout-en-bout : import complet d'un export OHADA réel (Perfecto) vers
le support DGI, en s'appuyant directement sur les fichiers réels du dépôt
(samples/) — pas de fixture intermédiaire.

Nécessite Windows + Microsoft Excel installé : run_import() pilote Excel
via COM (pywin32), sans mock. C'est volontairement un vrai test e2e, pas
un test unitaire.
"""
from pathlib import Path
import shutil

import openpyxl
import pytest

from easyOHADA import run_import

REPO_ROOT = Path(__file__).resolve().parents[2]
SRC_OHADA = REPO_ROOT / "samples" / "OHADAr HF 2025.xlsx"
DGI_TEMPLATE = REPO_ROOT / "samples" / "DGI-Etats-Financiers-BJ.xlsm"

pytestmark = pytest.mark.skipif(
    not SRC_OHADA.exists(),
    reason="fixture réelle absente, test ignoré",
)


def test_import_e2e_perfecto(tmp_path):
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

        # NOTE 7 : "Clients" — appariement flou (le libellé source OHADA
        # "...propriété Groupe" diffère du libellé DGI "...propriété et
        # Groupe", ce qui exerce le moteur fuzzy à seuil 0.72).
        ws_note7 = wb["NOTE 7"]
        assert ws_note7.cell(row=9, column=5).value == 31012624

        # NOTE 8 : "Etat et Collectivités publiques" — appariement exact.
        ws_note8 = wb["NOTE 8"]
        assert ws_note8.cell(row=11, column=5).value == 18391937
    finally:
        wb.close()
        if path_out.exists():
            path_out.unlink()
        if dgi_copie.exists():
            dgi_copie.unlink()
