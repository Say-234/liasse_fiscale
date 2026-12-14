from pathlib import Path
import pytest

from easyohada.adapters.ooxml_writer import OoxmlPatchWriter
from easyohada.core.mappers import (
    lire_ohada,
    mapper_bilan,
    mapper_note2,
    mapper_note34,
    mapper_resultat,
    mapper_tft,
    mapper_toutes_notes,
    remplir_infos_entreprise,
)
from easyohada.infrastructure.dgi_schema import SchemaDGI

OHADA = Path("samples/OHADAr HF 2025.xlsx")
DGI = Path("samples/DGI-Etats-Financiers-BJ.xlsm")
SCHEMA = Path("mappings/dgi_bj_2024.json")


@pytest.mark.skipif(not (OHADA.exists() and DGI.exists()), reason="Samples absents")
def test_mappers_complets_via_ooxml(tmp_path: Path) -> None:
    ohada = lire_ohada(OHADA)
    schema = SchemaDGI.depuis_json(SCHEMA) if SCHEMA.exists() else None
    journal = []
    sortie = tmp_path / "liasse_complete.xlsm"

    with OoxmlPatchWriter(DGI) as writer:
        remplir_infos_entreprise(writer, {
            "ifu": "1111111111111",
            "denomination": "SOCIETE TEST ANONYME",
            "date_ex_du": "01/01/2025",
            "date_ex_au": "31/12/2025",
            "date_ex_clos": "31/12/2025",
            "forme_jur_code": "1",
            "regime_code": "1",
            "pays_siege_code": "3",
        })
        nb_bilan = mapper_bilan(ohada, writer, journal=journal)
        nb_res = mapper_resultat(ohada, writer, journal=journal)
        nb_tft = mapper_tft(ohada, writer, journal=journal)
        mapper_note34(ohada, writer)
        mapper_note2(writer)
        mapper_toutes_notes(ohada, writer, schema, journal=journal)
        writer.save(sortie)

    assert sortie.exists()
    assert nb_bilan > 0 and nb_res > 0 and nb_tft > 0
    assert any(a.methode == "ref" for a in journal)
    fuzzy = [a for a in journal if a.methode == "fuzzy"]
    assert all(a.score is not None and a.score < 1.0 for a in fuzzy)
