from pathlib import Path

from openpyxl import load_workbook

from easyohada.core.mappers import lire_ohada
from scripts.generate_demo_data import IFU_DEMO, RAISON_SOCIALE_DEMO, generer_demo


def test_generateur_cree_un_classeur_demo_fictif_et_equilibre(
    tmp_path: Path,
) -> None:
    chemin = generer_demo(tmp_path / "demo_ohada_2025.xlsx")

    classeur = load_workbook(chemin, read_only=True, data_only=True)
    try:
        informations = classeur["INFORMATIONS"]
        assert informations["B1"].value == RAISON_SOCIALE_DEMO
        assert informations["B2"].value == IFU_DEMO
        assert informations["B6"].value == "SYSCOHADA révisé"

        bilan = classeur["BILAN"]
        assert bilan["F39"].value == bilan["K39"].value == 59_000_000
        assert bilan["G39"].value == bilan["L39"].value == 52_800_000
        assert bilan["K17"].value == 5_000_000
        assert bilan["L17"].value == 2_000_000

        resultat = classeur["RESULTAT"]
        assert resultat["E52"].value == bilan["K18"].value == 8_000_000
        assert resultat["F52"].value == bilan["L18"].value == 6_000_000

        tft = classeur["TFT"]
        assert tft["H10"].value + tft["H39"].value == tft["H40"].value
        assert tft["I10"].value + tft["I39"].value == tft["I40"].value
    finally:
        classeur.close()

    donnees = lire_ohada(chemin)
    assert "BILAN" in donnees
    assert "RESULTAT" in donnees
    assert "TFT" in donnees
    assert "NOTE 14" in donnees
