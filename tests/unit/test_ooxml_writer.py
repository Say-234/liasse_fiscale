import zipfile
from pathlib import Path

import openpyxl
import pytest
from lxml import etree

from easyohada.adapters.ooxml_writer import OoxmlPatchWriter

MODELE_DGI = Path("samples/DGI-Etats-Financiers-BJ.xlsm")
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _creer_classeur_avec_calc_pr(path: Path, calc_pr_present: bool) -> None:
    wb = openpyxl.Workbook()
    wb.active.title = "BILAN"
    wb.save(path)

    with zipfile.ZipFile(path, "r") as zin:
        fichiers = {item.filename: (item, zin.read(item.filename)) for item in zin.infolist()}

    workbook_xml = etree.fromstring(fichiers["xl/workbook.xml"][1])
    calc_pr = workbook_xml.find(f"{{{NS_MAIN}}}calcPr")
    if calc_pr_present:
        assert calc_pr is not None
        calc_pr.attrib.pop("fullCalcOnLoad", None)
        calc_pr.set("calcId", "191029")
        calc_pr.set("forceFullCalc", "0")
    elif calc_pr is not None:
        workbook_xml.remove(calc_pr)

    item, _ = fichiers["xl/workbook.xml"]
    fichiers["xl/workbook.xml"] = (
        item,
        etree.tostring(workbook_xml, xml_declaration=True, encoding="UTF-8", standalone=True),
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item, data in fichiers.values():
            zout.writestr(item, data)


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


@pytest.mark.parametrize("calc_pr_present", [True, False])
def test_ooxml_writer_active_recalcul_complet_sans_modifier_autres_noeuds(
    tmp_path: Path, calc_pr_present: bool
) -> None:
    modele = tmp_path / "modele.xlsx"
    sortie = tmp_path / "sortie.xlsx"
    _creer_classeur_avec_calc_pr(modele, calc_pr_present)

    with zipfile.ZipFile(modele) as zin:
        workbook_avant = etree.fromstring(zin.read("xl/workbook.xml"))
    noeuds_avant = [
        etree.tostring(node, method="c14n")
        for node in workbook_avant
        if node.tag != f"{{{NS_MAIN}}}calcPr"
    ]

    with OoxmlPatchWriter(modele) as writer:
        writer.save(sortie)

    with zipfile.ZipFile(sortie) as zout:
        workbook_apres = etree.fromstring(zout.read("xl/workbook.xml"))

    calc_pr = workbook_apres.find(f"{{{NS_MAIN}}}calcPr")
    assert calc_pr is not None
    assert calc_pr.get("fullCalcOnLoad") == "1"
    assert [
        etree.tostring(node, method="c14n")
        for node in workbook_apres
        if node.tag != f"{{{NS_MAIN}}}calcPr"
    ] == noeuds_avant
    assert workbook_apres.attrib == workbook_avant.attrib

    if calc_pr_present:
        assert calc_pr.get("calcId") == "191029"
        assert calc_pr.get("forceFullCalc") == "0"
