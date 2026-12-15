from unittest.mock import MagicMock, call

from easyohada.core.mappers import mapper_toutes_notes


def test_mapper_note14_ecrit_les_exercices_dans_f_et_g() -> None:
    rows_note14 = [[None] * 10 for _ in range(26)]
    rows_note14[25] = [None, "Report à nouveau", -1234, -567, -667]
    lignes_dgi = {("NOTE 14", 22, 1): "Report à nouveau"}

    writer = MagicMock()
    writer.has_sheet.return_value = True
    writer.max_row.return_value = 22
    writer.read_cell.side_effect = lambda feuille, ligne, colonne: lignes_dgi.get(
        (feuille, ligne, colonne)
    )

    mapper_toutes_notes(
        {"NOTE 14": rows_note14},
        writer,
        schema=None,
        log_fn=lambda _: None,
    )

    assert writer.write_cell.call_args_list == [
        call("NOTE 14", 22, 6, -1234.0),
        call("NOTE 14", 22, 7, -567.0),
    ]
