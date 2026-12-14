import zipfile
from pathlib import Path

import openpyxl
import pytest

from easyohada.adapters.ooxml_writer import OoxmlPatchWriter

MODELE_DGI = Path("samples/DGI-Etats-Financiers-BJ.xlsm")


@pytest.mark.skipif(not MODELE_DGI.exists(), reason="Modèle DGI absent")
def test_ooxml_writer_preserve_vba_drawings_et_formules(tmp_path: Path) -> None:
    sortie = tmp_path / "liasse_test.xlsm"

    with OoxmlPatchWriter(MODELE_DGI) as writer:
        assert writer.has_sheet("GARDE")
        assert writer.write_cell("GARDE", 10, 3, "ENTREPRISE TEST") is True
        # 0 et néant doivent être ignorés
        assert writer.write_cell("GARDE", 11, 3, 0) is False
        assert writer.write_cell("GARDE", 11, 3, "néant") is False
        # IFU en texte et code FICHE R2 avec apostrophe
        assert writer.write_cell("Export XML", 11, 7, "1234567890123") is True
        writer.save(sortie)

    assert sortie.exists()
    with zipfile.ZipFile(MODELE_DGI) as zin, zipfile.ZipFile(sortie) as zout:
        assert "xl/vbaProject.bin" in zout.namelist()
        assert zout.read("xl/vbaProject.bin") == zin.read("xl/vbaProject.bin")
        drawings_in = {n for n in zin.namelist() if n.startswith("xl/drawings/")}
        drawings_out = {n for n in zout.namelist() if n.startswith("xl/drawings/")}
        assert drawings_in == drawings_out

    wb_check = openpyxl.load_workbook(sortie, data_only=False)
    assert wb_check["GARDE"]["C10"].value == "ENTREPRISE TEST"
    assert wb_check["Export XML"]["G11"].value == "1234567890123"
    assert isinstance(wb_check["Export XML"]["G11"].value, str)
    wb_check.close()
