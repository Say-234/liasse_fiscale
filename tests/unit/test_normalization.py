import datetime as dt
import pytest

from easyohada.domain.normalization import (
    appliquer_signe,
    chercher_entry,
    formater_date_dgi,
    normaliser,
    normaliser_note_ref,
)


def test_normaliser_conserve_accents_et_nettoie_espaces() -> None:
    assert normaliser("  Frais\xa0\tfinanciers\n assimilés  ") == "frais financiers assimilés"
    assert normaliser(None) == ""


@pytest.mark.parametrize(
    "valeur,signe_ohada,signe_col,signe_lbl,attendu",
    [
        (0, "+", "-", "", None),          # B4 : 0 -> None
        (0.0, "", "", "", None),
        (1500, "-", "+", "+", -1500.0),    # Priorité absolue à signe_ohada (RESULTAT)
        (-1500, "+", "-", "-", 1500.0),
        (250, "", "-", "", -250.0),        # Repli sur signe_dgi_col (TFT)
        (-250, "", "inv", "", 250.0),      # Inversion (FD)
        (-250, "", "as_is", "", -250.0),   # Conservation (FE)
        (-400, "", "", "", -400.0),        # Neutre (FA)
        ("Néant", "", "-", "", "Néant"),   # Texte laissé au filtre d'écriture
    ],
)
def test_appliquer_signe_regles_metier(
    valeur, signe_ohada, signe_col, signe_lbl, attendu
) -> None:
    assert appliquer_signe(valeur, signe_ohada, signe_col, signe_lbl) == attendu


def test_chercher_entry_cascade_ref_exact_fuzzy() -> None:
    idx_ref = {"CA": {"id": 1}}
    idx_lbl = {"capital social": {"id": 1}, "frais bancaires": {"id": 2}}

    entry, m, score = chercher_entry("CA", "autre", idx_ref, idx_lbl)
    assert (entry["id"], m, score) == (1, "ref", None)

    entry, m, score = chercher_entry("XX", "capital social", idx_ref, idx_lbl)
    assert (entry["id"], m, score) == (1, "exact", None)

    entry, m, score = chercher_entry("XX", "frais bancaire", idx_ref, idx_lbl, seuil=0.72)
    assert entry["id"] == 2 and m == "fuzzy" and score is not None and score >= 0.72

    # Libellé <= 3 caractères : pas de fuzzy
    assert chercher_entry(None, "abc", idx_ref, idx_lbl) == (None, None, None)


def test_normaliser_note_ref_et_date() -> None:
    assert normaliser_note_ref(21.0) == "21"
    assert formater_date_dgi("2025-12-31") == "31/12/2025"
    assert formater_date_dgi(dt.datetime(2025, 1, 1)) == "01/01/2025"
    assert formater_date_dgi("néant") is None
