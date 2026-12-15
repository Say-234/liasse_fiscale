from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
from lxml import etree
from openpyxl.utils import column_index_from_string, get_column_letter

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_IGNORED_STRINGS = {"none", "neant", "néant", ".", "-", "placeholder"}
_CELL_RE = re.compile(r"^([A-Z]+)(\d+)$")
_CALC_PR_FOLLOWING_TAGS = {
    f"{{{NS_MAIN}}}{name}"
    for name in (
        "oleSize",
        "customWorkbookViews",
        "pivotCaches",
        "smartTagPr",
        "smartTagTypes",
        "webPublishing",
        "fileRecoveryPr",
        "webPublishObjects",
        "extLst",
    )
}


def nettoyer_valeur_ecriture(valeur: Any, *, allow_zero: bool = False) -> Any | None:
    """Applique les règles d'écriture standard; allow_zero autorise un zéro arbitré."""
    if valeur is None:
        return None
    if isinstance(valeur, str):
        v_clean = valeur.strip()
        if not v_clean or v_clean.lower() in _IGNORED_STRINGS:
            return None
        return v_clean
    if (
        not allow_zero
        and isinstance(valeur, (int, float))
        and not isinstance(valeur, bool)
        and valeur == 0
    ):
        return None
    return valeur


def _col_from_coord(coord: str) -> int:
    m = _CELL_RE.match(coord)
    return column_index_from_string(m.group(1)) if m else 0


class OoxmlPatchWriter:
    """Écrit dans un .xlsm en copiant le ZIP d'origine bit à bit et en patchant le XML."""

    def __init__(self, template_path: str | Path) -> None:
        self.template_path = Path(template_path)
        self._wb = openpyxl.load_workbook(self.template_path, data_only=False)
        self._sheet_map: dict[str, str] = {
            name.strip().upper(): name for name in self._wb.sheetnames
        }
        self._patches: dict[str, dict[tuple[int, int], Any]] = {}

    def close(self) -> None:
        self._wb.close()

    def __enter__(self) -> OoxmlPatchWriter:
        return self

    def __exit__(self, *_: object) -> None:
        self.close()

    def _resolve_sheet(self, nom: str) -> str | None:
        return self._sheet_map.get(nom.strip().upper())

    def _resolve_coord(self, real_name: str, row: int, col: int) -> tuple[int, int]:
        ws = self._wb[real_name]
        for rng in ws.merged_cells.ranges:
            if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
                return rng.min_row, rng.min_col
        return row, col

    def has_sheet(self, nom: str) -> bool:
        return self._resolve_sheet(nom) is not None

    def max_row(self, nom_feuille: str) -> int:
        real_name = self._resolve_sheet(nom_feuille)
        return self._wb[real_name].max_row if real_name else 0

    def has_formula(self, nom_feuille: str, row: int, col: int) -> bool:
        real_name = self._resolve_sheet(nom_feuille)
        if not real_name:
            return False
        cell = self._wb[real_name].cell(row=row, column=col)
        return cell.data_type == "f" or (
            isinstance(cell.value, str) and cell.value.startswith("=")
        )

    def read_cell(self, nom_feuille: str, row: int, col: int) -> Any:
        real_name = self._resolve_sheet(nom_feuille)
        if not real_name:
            return None
        patched = self._patches.get(real_name, {}).get((row, col))
        if patched is not None:
            return patched
        return self._wb[real_name].cell(row=row, column=col).value

    def write_cell(
        self,
        nom_feuille: str,
        row: int,
        col: int,
        valeur: Any,
        *,
        allow_zero: bool = False,
    ) -> bool:
        real_name = self._resolve_sheet(nom_feuille)
        if not real_name:
            return False
        clean = nettoyer_valeur_ecriture(valeur, allow_zero=allow_zero)
        if clean is None:
            return False
        row, col = self._resolve_coord(real_name, row, col)
        if self.has_formula(real_name, row, col):
            return False
        self._patches.setdefault(real_name, {})[(row, col)] = clean
        return True

    def save(self, output_path: str | Path) -> Path:
        out = Path(output_path)
        out.parent.mkdir(parents=True, exist_ok=True)

        with zipfile.ZipFile(self.template_path, "r") as zin:
            wb_xml = etree.fromstring(zin.read("xl/workbook.xml"))
            calc_pr = wb_xml.find(f"{{{NS_MAIN}}}calcPr")
            if calc_pr is None:
                calc_pr = etree.Element(f"{{{NS_MAIN}}}calcPr")
                insert_pos = next(
                    (
                        i
                        for i, child in enumerate(wb_xml)
                        if child.tag in _CALC_PR_FOLLOWING_TAGS
                    ),
                    len(wb_xml),
                )
                wb_xml.insert(insert_pos, calc_pr)
            calc_pr.set("fullCalcOnLoad", "1")
            patched_bytes: dict[str, bytes] = {
                "xl/workbook.xml": etree.tostring(
                    wb_xml,
                    xml_declaration=True,
                    encoding="UTF-8",
                    standalone=True,
                )
            }

            rels_xml = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
            rels = {el.attrib["Id"]: el.attrib["Target"] for el in rels_xml}

            sheet_targets: dict[str, str] = {}
            for sh in wb_xml.iter(f"{{{NS_MAIN}}}sheet"):
                name = sh.attrib["name"]
                if name in self._patches:
                    rid = sh.attrib[f"{{{NS_REL}}}id"]
                    target = rels[rid].lstrip("/")
                    if not target.startswith("xl/"):
                        target = f"xl/{target}"
                    sheet_targets[target] = name

            for target, sheet_name in sheet_targets.items():
                root = etree.fromstring(zin.read(target))
                self._apply_patches_to_xml(root, self._patches[sheet_name])
                patched_bytes[target] = etree.tostring(
                    root, xml_declaration=True, encoding="UTF-8", standalone=True
                )

            with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = patched_bytes.get(item.filename)
                    if data is None:
                        data = zin.read(item.filename)
                    zout.writestr(item, data)

        return out

    @staticmethod
    def _apply_patches_to_xml(root: etree._Element, coords: dict[tuple[int, int], Any]) -> None:
        sheet_data = root.find(f"{{{NS_MAIN}}}sheetData")
        if sheet_data is None:
            return

        rows_by_num: dict[int, etree._Element] = {
            int(r.attrib["r"]): r for r in sheet_data if "r" in r.attrib
        }

        for (row_idx, col_idx), valeur in sorted(coords.items()):
            row_el = rows_by_num.get(row_idx)
            if row_el is None:
                row_el = etree.Element(f"{{{NS_MAIN}}}row", r=str(row_idx))
                insert_pos = next(
                    (i for i, existing in enumerate(sheet_data) if int(existing.attrib.get("r", 0)) > row_idx),
                    len(sheet_data),
                )
                sheet_data.insert(insert_pos, row_el)
                rows_by_num[row_idx] = row_el

            coord = f"{get_column_letter(col_idx)}{row_idx}"
            cell_el = next((c for c in row_el if c.attrib.get("r") == coord), None)
            if cell_el is None:
                cell_el = etree.Element(f"{{{NS_MAIN}}}c", r=coord)
                insert_pos = next(
                    (i for i, existing in enumerate(row_el) if _col_from_coord(existing.attrib.get("r", "")) > col_idx),
                    len(row_el),
                )
                row_el.insert(insert_pos, cell_el)

            for child in list(cell_el):
                cell_el.remove(child)

            if isinstance(valeur, (int, float)) and not isinstance(valeur, bool):
                cell_el.attrib.pop("t", None)
                v_el = etree.SubElement(cell_el, f"{{{NS_MAIN}}}v")
                v_el.text = str(valeur)
            else:
                texte = str(valeur)
                if texte.startswith("'"):
                    texte = texte[1:]
                cell_el.attrib["t"] = "inlineStr"
                is_el = etree.SubElement(cell_el, f"{{{NS_MAIN}}}is")
                t_el = etree.SubElement(is_el, f"{{{NS_MAIN}}}t")
                t_el.text = texte
