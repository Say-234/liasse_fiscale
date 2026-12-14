from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Callable

from openpyxl import load_workbook

from easyohada.core.ports import WorkbookWriter
from easyohada.domain.controles import Appariement
from easyohada.domain.normalization import (
    appliquer_signe,
    chercher_entry,
    formater_date_dgi,
    lire_signe_libelle_dgi,
    normaliser,
    normaliser_note_ref,
)
from easyohada.infrastructure.dgi_schema import SchemaDGI
from easyohada.infrastructure.ohada_reader import (
    indexer_par_libelle,
    indexer_par_ref,
    lire_postes,
)

LogFn = Callable[[str], None]

SIGNES_RESULTAT = {
    "TA": "+", "RA": "-", "RB": "-/+", "TB": "+", "TC": "+", "TD": "+",
    "TE": "-/+", "TF": "+", "TG": "+", "TH": "+", "TI": "+",
    "RC": "-", "RD": "-/+", "RE": "-", "RF": "-/+", "RG": "-", "RH": "-", "RI": "-", "RJ": "-",
    "RK": "-", "TJ": "+", "RL": "-",
    "TK": "+", "TL": "+", "TM": "+", "RM": "-", "RN": "-",
    "TN": "+", "TO": "+", "RO": "-", "RP": "-", "RQ": "-", "RS": "-",
}

SIGNES_TFT = {
    "FA": "", "FB": "-", "FC": "-", "FD": "inv", "FE": "as_is",
    "FF": "-", "FG": "-", "FH": "-", "FI": "+", "FJ": "+",
    "FK": "+", "FL": "+", "FM": "-", "FN": "-",
    "FO": "+", "FP": "+", "FQ": "-",
}

TOTAUX_TFT = {"ZA", "ZB", "ZC", "ZD", "ZE", "ZF", "ZG", "ZH"}

NOTE34_MAP = [
    (9, 11, ""), (10, 12, ""), (11, 13, ""), (12, 14, ""), (13, 15, ""),
    (14, 16, ""), (15, 17, ""), (16, 18, ""), (17, 19, ""),
    (19, 21, ""), (20, 22, "+"), (21, 23, "-"), (22, 24, ""),
    (23, 25, "+"), (24, 26, "+"), (25, 27, "+"), (26, 28, "+"), (27, 29, "+"),
    (28, 30, "-"), (29, 31, "-"), (68, 32, "-"), (30, 33, "-"), (31, 34, "-"),
    (33, 36, "-"),
    (36, 39, ""), (37, 40, ""),
    (39, 42, ""), (40, 43, "+"), (41, 44, ""), (42, 45, "-"), (43, 46, ""),
    (44, 47, "+"), (45, 48, "-"), (46, 49, ""), (47, 50, "+"), (48, 51, "-"),
    (49, 52, ""), (50, 53, ""), (52, 54, ""), (53, 55, ""),
    (55, 57, ""), (56, 58, ""), (57, 59, ""), (58, 60, ""),
    (60, 62, "+"), (61, 63, "-"), (62, 64, ""),
]

NOTES_CONFIG = [
    ("NOTE 1", "NOTE 1", 0, 2, None, 11, 0, 5, None, 9),
    ("NOTE 3A", "NOTE 3A", 0, 1, 2, 11, 0, 3, 4, 10),
    ("NOTE 3B", "NOTE 3B", 0, 1, 2, 9, 0, 4, 5, 10),
    ("NOTE 3C", "NOTE 3C", 0, 1, 2, 14, 0, 3, 4, 10),
    ("NOTE 4", "NOTE 4", 0, 1, 2, 12, 0, 5, 6, 8),
    ("NOTE 5", "NOTE 5", 0, 2, 3, 13, 0, 4, 6, 7),
    ("NOTE 6", "NOTE 6", 0, 1, 2, 11, 0, 4, 6, 8),
    ("NOTE 7", "NOTE 7", 0, 1, 2, 11, 0, 4, 5, 8),
    ("NOTE 8", "NOTE 8", 0, 1, 2, 13, 0, 4, 5, 8),
    ("NOTE 9", "NOTE 9", 0, 1, 2, 9, 0, 4, 6, 8),
    ("NOTE 10", "NOTE 10", 0, 1, 2, 9, 0, 4, 6, 8),
    ("NOTE 11", "NOTE 11", 1, 2, 3, 11, 0, 4, 6, 8),
    ("NOTE 14", "NOTE 14", 1, 2, 3, 9, 0, 5, 6, 8),
    ("NOTE 15A", "NOTE 15A", 0, 2, 3, 9, 0, 4, 5, 8),
    ("NOTES 15B", "NOTE 15B", 0, 2, 3, 9, 0, 6, 7, 8),
    ("NOTE 16A", "NOTE 16A", 0, 1, 2, 9, 0, 4, 5, 8),
    ("NOTE 16B", "NOTE 16B", 0, 1, 2, 10, 0, 7, 8, 8),
    ("NOTE 16B bis", "NOTE 16B BIS", 0, 1, 2, 11, 0, 7, 8, 8),
    ("NOTE 16C", "NOTE 16C", 0, 1, 2, 12, 0, 6, 7, 8),
    ("NOTE 17", "NOTE 17", 0, 1, 2, 9, 0, 5, 6, 8),
    ("NOTE 18", "NOTE 18", 0, 1, 2, 9, 0, 4, 5, 8),
    ("NOTE 19", "NOTE 19", 0, 1, 2, 8, 0, 4, 5, 8),
    ("NOTE 20", "NOTE 20", 0, 1, 2, 10, 0, 5, 6, 8),
    ("NOTE 21", "NOTE 21", 0, 1, 2, 12, 0, 5, 6, 8),
    ("NOTE 22", "NOTE 22", 0, 1, 2, 10, 0, 5, 6, 8),
    ("NOTE 23", "NOTE 23", 0, 1, 2, 9, 0, 5, 6, 8),
    ("NOTE 24", "NOTE 24", 0, 1, 2, 9, 0, 5, 6, 8),
    ("NOTE 25", "NOTE 25", 0, 1, 2, 10, 0, 6, 7, 8),
    ("NOTE 26", "NOTE 26", 0, 1, 2, 9, 0, 5, 6, 8),
    ("NOTE 27A", "NOTE 27A", 0, 1, 2, 10, 0, 5, 6, 8),
    ("NOTE 28", "NOTE 28", 0, 1, 5, 11, 0, 4, 8, 10),
    ("NOTE 29", "NOTE 29", 0, 1, 2, 9, 0, 5, 6, 8),
    ("NOTE 30", "NOTE 30", 0, 1, 2, 9, 0, 5, 6, 8),
    ("NOTE 31", "NOTE 31", 0, 1, 2, 9, 0, 6, 7, 8),
]


def _val(rows: list[list[Any]], row_i: int, col_i: int | None, default: Any = None) -> Any:
    if col_i is None or row_i >= len(rows):
        return default
    row = rows[row_i]
    return row[col_i] if col_i < len(row) else default


def lire_ohada(path: str | Path) -> dict[str, list[list[Any]]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return {name: [list(r) for r in wb[name].iter_rows(values_only=True)] for name in wb.sheetnames}
    finally:
        wb.close()


def construire_index(
    rows_ohada: list[list[Any]],
    col_ref: int | None = None,
    col_lbl: int | None = None,
    col_signe: int | None = None,
    col_n: int | None = None,
    col_n1: int | None = None,
    row_debut: int | None = None,
) -> tuple[dict[str, Any], dict[str, Any]]:
    col_valeurs: dict[str, int] = {}
    if col_n is not None:
        col_valeurs["N"] = col_n
    if col_n1 is not None:
        col_valeurs["N1"] = col_n1

    postes = lire_postes(
        rows_ohada,
        feuille="",
        col_ref=col_ref,
        col_lbl=col_lbl,
        col_signe=col_signe,
        col_valeurs=col_valeurs or None,
        row_debut=row_debut,
        auto_detect=False,
    )
    return indexer_par_ref(postes), indexer_par_libelle(postes)


def obtenir_max_row_onglet(schema: SchemaDGI | None, nom_onglet: str) -> int | None:
    if not schema:
        return None
    max_row = 0
    nom_n = nom_onglet.strip().upper()
    for t in schema.tableaux:
        if t.onglet and t.onglet.strip().upper() == nom_n:
            t_row = 0
            if t.derniere_cellule:
                m = re.search(r"\d+", t.derniere_cellule)
                if m:
                    t_row = int(m.group())
            if t_row <= 0:
                for c in t.champs:
                    cel = c.cellule_reelle or c.cellule_declare
                    if cel:
                        m = re.search(r"\d+", cel)
                        if m:
                            t_row = max(t_row, int(m.group()))
            max_row = max(max_row, t_row)
    return max_row if max_row > 0 else None


def _appariement(
    feuille: str, ligne: int, ref_dgi: str, lbl_dgi: str,
    methode: str, score: float | None, entry: dict[str, Any], note_ref: Any = None,
) -> Appariement:
    return Appariement(
        feuille_dgi=feuille,
        ligne_dgi=ligne,
        ref_dgi=ref_dgi or None,
        libelle_dgi=lbl_dgi,
        methode=methode,
        score=score,
        libelle_source_ohada=entry["lbl"],
        valeur_N=entry["N"],
        valeur_N1=entry["N1"],
        note_ref=normaliser_note_ref(note_ref),
    )


def copier_feuille_generique(
    rows_ohada: list[list[Any]],
    writer: WorkbookWriter,
    o_col_ref: int | None, o_col_lbl: int, o_col_signe: int | None, o_col_n: int | None, o_col_n1: int | None, o_row_debut: int,
    d_col_ref: int | None, d_col_lbl: int, d_col_signe: int | None, d_col_n: int | None, d_col_n1: int | None, d_row_debut: int,
    nom_feuille: str,
    log_fn: LogFn = print,
    seuil: float = 0.72,
    max_row: int | None = None,
    journal: list[Appariement] | None = None,
) -> tuple[int, int]:
    idx_ref, idx_lbl = construire_index(rows_ohada, o_col_ref, o_col_lbl, o_col_signe, o_col_n, o_col_n1, o_row_debut)
    last_row = max_row if (max_row and max_row > 0) else writer.max_row(nom_feuille)
    nb_ok = nb_miss = 0

    for d_r in range(d_row_debut + 1, last_row + 1):
        ref_dgi = normaliser(writer.read_cell(nom_feuille, d_r, d_col_ref + 1)) if d_col_ref is not None else ""
        lbl_raw = writer.read_cell(nom_feuille, d_r, d_col_lbl + 1)
        lbl_dgi = normaliser(lbl_raw)
        if not ref_dgi and not lbl_dgi:
            continue

        signe_col = str(writer.read_cell(nom_feuille, d_r, d_col_signe + 1) or "").strip() if d_col_signe is not None else ""
        signe_lbl = lire_signe_libelle_dgi(str(lbl_raw or ""))
        entry, methode, score = chercher_entry(ref_dgi, lbl_dgi, idx_ref, idx_lbl, seuil)

        if entry and methode:
            if d_col_n is not None:
                writer.write_cell(nom_feuille, d_r, d_col_n + 1, appliquer_signe(entry["N"], entry["signe"], signe_col, signe_lbl))
            if d_col_n1 is not None:
                writer.write_cell(nom_feuille, d_r, d_col_n1 + 1, appliquer_signe(entry["N1"], entry["signe"], signe_col, signe_lbl))
            nb_ok += 1
            if journal is not None:
                journal.append(_appariement(nom_feuille, d_r, ref_dgi, lbl_dgi, methode, score, entry))
        else:
            nb_miss += 1

    log_fn(f"    {nom_feuille} : {nb_ok} lignes copiées, {nb_miss} non trouvées")
    return nb_ok, nb_miss


def mapper_bilan(ohada: dict[str, Any], writer: WorkbookWriter, log_fn: LogFn = print, journal: list[Appariement] | None = None) -> int:
    rows_o = ohada.get("BILAN", [])
    if not rows_o or not writer.has_sheet("BILAN"):
        return 0
    idx_ref_a, idx_lbl_a = construire_index(rows_o, 0, 1, None, 5, 6, 9)
    idx_ref_p, idx_lbl_p = construire_index(rows_o, 7, 8, None, 10, 11, 9)
    nb_ok = 0

    for d_r in range(11, writer.max_row("BILAN") + 1):
        ref_a = normaliser(writer.read_cell("BILAN", d_r, 1))
        lbl_a = normaliser(writer.read_cell("BILAN", d_r, 2))
        entry_a, m_a, s_a = chercher_entry(ref_a, lbl_a, idx_ref_a, idx_lbl_a)
        if entry_a and m_a:
            o_r = next((i for i, r in enumerate(rows_o) if normaliser(_val(rows_o, i, 0)) == ref_a), None)
            if o_r is not None:
                writer.write_cell("BILAN", d_r, 6, _val(rows_o, o_r, 3))
                writer.write_cell("BILAN", d_r, 7, _val(rows_o, o_r, 4))
            writer.write_cell("BILAN", d_r, 8, entry_a["N"])
            writer.write_cell("BILAN", d_r, 9, entry_a["N1"])
            nb_ok += 1
            if journal is not None:
                journal.append(_appariement("BILAN", d_r, ref_a, lbl_a, m_a, s_a, entry_a, writer.read_cell("BILAN", d_r, 5)))

        ref_p = normaliser(writer.read_cell("BILAN", d_r, 10))
        lbl_p = normaliser(writer.read_cell("BILAN", d_r, 11))
        entry_p, m_p, s_p = chercher_entry(ref_p, lbl_p, idx_ref_p, idx_lbl_p)
        if entry_p and m_p:
            writer.write_cell("BILAN", d_r, 13, entry_p["N"])
            writer.write_cell("BILAN", d_r, 14, entry_p["N1"])
            nb_ok += 1
            if journal is not None:
                journal.append(_appariement("BILAN", d_r, ref_p, lbl_p, m_p, s_p, entry_p, writer.read_cell("BILAN", d_r, 12)))

    log_fn(f"    BILAN : {nb_ok} entrées copiées")
    return nb_ok


def mapper_resultat(ohada: dict[str, Any], writer: WorkbookWriter, log_fn: LogFn = print, journal: list[Appariement] | None = None) -> int:
    rows_o = ohada.get("RESULTAT", [])
    if not rows_o or not writer.has_sheet("RESULTAT"):
        return 0
    idx_ref, idx_lbl = construire_index(rows_o, 0, 1, 2, 4, 5, 8)
    nb_ok = 0

    for d_r in range(11, writer.max_row("RESULTAT") + 1):
        ref_dgi = normaliser(writer.read_cell("RESULTAT", d_r, 1))
        lbl_dgi = normaliser(writer.read_cell("RESULTAT", d_r, 2))
        if (not ref_dgi and not lbl_dgi) or ref_dgi in ("ref", "(1):", "(2):"):
            continue
        signe_col = str(writer.read_cell("RESULTAT", d_r, 7) or "").strip()
        signe_final = SIGNES_RESULTAT.get(ref_dgi.upper(), "") or signe_col
        entry, methode, score = chercher_entry(ref_dgi, lbl_dgi, idx_ref, idx_lbl)
        if entry and methode:
            writer.write_cell("RESULTAT", d_r, 9, appliquer_signe(entry["N"], entry["signe"], signe_final, ""))
            writer.write_cell("RESULTAT", d_r, 10, appliquer_signe(entry["N1"], entry["signe"], signe_final, ""))
            nb_ok += 1
            if journal is not None:
                journal.append(_appariement("RESULTAT", d_r, ref_dgi, lbl_dgi, methode, score, entry, writer.read_cell("RESULTAT", d_r, 8)))

    log_fn(f"    RESULTAT : {nb_ok} lignes")
    return nb_ok


def mapper_tft(ohada: dict[str, Any], writer: WorkbookWriter, log_fn: LogFn = print, journal: list[Appariement] | None = None) -> int:
    rows_o = ohada.get("TFT", [])
    if not rows_o or not writer.has_sheet("TFT"):
        return 0
    idx_ref, idx_lbl = construire_index(rows_o, 1, 2, None, 7, 8, 9)
    nb_ok = 0

    for d_r in range(9, writer.max_row("TFT") + 1):
        ref_dgi = normaliser(writer.read_cell("TFT", d_r, 1))
        lbl_dgi = normaliser(writer.read_cell("TFT", d_r, 2))
        if (not ref_dgi and not lbl_dgi) or ref_dgi in ("ref", "(1)", "(2)", "(3)", "(4)"):
            continue
        if ref_dgi.upper() in TOTAUX_TFT or d_r == 17:
            continue
        signe_final = SIGNES_TFT.get(ref_dgi.upper(), "")
        entry, methode, score = chercher_entry(ref_dgi, lbl_dgi, idx_ref, idx_lbl)
        if entry and methode:
            writer.write_cell("TFT", d_r, 9, appliquer_signe(entry["N"], "", signe_final, ""))
            writer.write_cell("TFT", d_r, 10, appliquer_signe(entry["N1"], "", signe_final, ""))
            nb_ok += 1
            if journal is not None:
                journal.append(_appariement("TFT", d_r, ref_dgi, lbl_dgi, methode, score, entry, writer.read_cell("TFT", d_r, 8)))

    za = idx_ref.get("za") or idx_lbl.get("trésorerie nette au 1er janvier")
    if za:
        writer.write_cell("TFT", 10, 9, za["N"])
        writer.write_cell("TFT", 10, 10, za["N1"])
    elif len(rows_o) > 10:
        writer.write_cell("TFT", 10, 9, _val(rows_o, 10, 7))
        writer.write_cell("TFT", 10, 10, _val(rows_o, 10, 8))

    log_fn(f"    TFT : {nb_ok} lignes")
    return nb_ok


def mapper_note34(ohada: dict[str, Any], writer: WorkbookWriter, log_fn: LogFn = print) -> int:
    rows_o = ohada.get("NOTE 34", [])
    if not rows_o or not writer.has_sheet("NOTE 34"):
        return 0
    nb_ok = 0
    for o_row_0, d_row_1, signe_dgi in NOTE34_MAP:
        v_n = _val(rows_o, o_row_0, 2)
        v_n1 = _val(rows_o, o_row_0, 3)
        if v_n is None and v_n1 is None:
            continue
        if signe_dgi == "-":
            vd_n = -abs(float(v_n)) if v_n is not None else None
            vd_n1 = -abs(float(v_n1)) if v_n1 is not None else None
        elif signe_dgi == "+":
            vd_n = abs(float(v_n)) if v_n is not None else None
            vd_n1 = abs(float(v_n1)) if v_n1 is not None else None
        else:
            vd_n = float(v_n) if v_n is not None else None
            vd_n1 = float(v_n1) if v_n1 is not None else None
        writer.write_cell("NOTE 34", d_row_1, 6, vd_n)
        writer.write_cell("NOTE 34", d_row_1, 7, vd_n1)
        nb_ok += 1
    log_fn(f"    NOTE 34 : {nb_ok} lignes")
    return nb_ok


def mapper_note2(writer: WorkbookWriter, log_fn: LogFn = print) -> None:
    if not writer.has_sheet("NOTE 2"):
        return
    textes = {
        9: "Les états financiers sont établis en conformité avec le Système comptable OHADA et l'Acte uniforme relatif au droit comptable et à l'information financière",
        11: "Les états financiers ont été confectionnés dans le respect des postulats, des conventions et des règles d'évaluation édictées par le SYSCOHADA et l'Acte Uniforme.",
        13: "Respect de tous les postulats et conventions comptables sans aucune dérogation.",
        15: "Pas d'informations complémentaires relatives aux autres états financiers.",
    }
    for ligne, texte in textes.items():
        writer.write_cell("NOTE 2", ligne, 1, texte)
    log_fn("    NOTE 2 : texte SYSCOHADA écrit")


def mapper_toutes_notes(
    ohada: dict[str, Any],
    writer: WorkbookWriter,
    schema: SchemaDGI | None,
    log_fn: LogFn = print,
    journal: list[Appariement] | None = None,
) -> None:
    for nom_o, nom_d, o_lbl, o_n, o_n1, o_deb, d_lbl, d_n, d_n1, d_deb in NOTES_CONFIG:
        rows_o = ohada.get(nom_o, [])
        if not rows_o or not writer.has_sheet(nom_d):
            continue
        copier_feuille_generique(
            rows_o, writer,
            None, o_lbl, None, o_n, o_n1, o_deb,
            None, d_lbl, None, d_n, d_n1, d_deb,
            nom_feuille=nom_d,
            log_fn=log_fn,
            max_row=obtenir_max_row_onglet(schema, nom_d),
            journal=journal,
        )


def remplir_infos_entreprise(writer: WorkbookWriter, infos: dict[str, Any], log_fn: LogFn = print) -> None:
    def t(key: str) -> str | None:
        v = str(infos.get(key, "")).strip()
        return v or None

    def n(key: str, default: float | None = None) -> float | None:
        v = str(infos.get(key, "")).strip()
        if not v or v.lower() in ("néant", "neant", "none"):
            return default
        try:
            return float(v.replace(" ", "").replace("\xa0", ""))
        except ValueError:
            return default

    def fmt_code2(v: Any) -> str | None:
        if v is None:
            return None
        s = str(v).strip()
        if not s:
            return None
        if s.isdigit() and len(s) == 1:
            return "'0" + s
        if len(s) == 2 and s.startswith("0"):
            return "'" + s
        return s

    ifu_txt = t("ifu")
    date_ex_clos = formater_date_dgi(infos.get("date_ex_clos"))
    date_ex_du = formater_date_dgi(infos.get("date_ex_du"))
    date_ex_au = formater_date_dgi(infos.get("date_ex_au"))
    date_arrete = formater_date_dgi(infos.get("date_arrete"))
    date_sig = formater_date_dgi(infos.get("date_signature"))

    annee = None
    if date_ex_au and len(date_ex_au) == 10:
        annee = date_ex_au.split("/")[-1]
    elif date_ex_clos and len(date_ex_clos) == 10:
        annee = date_ex_clos.split("/")[-1]

    if writer.has_sheet("Export XML"):
        writer.write_cell("Export XML", 11, 7, ifu_txt)
        if annee:
            writer.write_cell("Export XML", 12, 7, str(annee))

    if writer.has_sheet("GARDE"):
        writer.write_cell("GARDE", 9, 4, t("centre_depot"))
        writer.write_cell("GARDE", 17, 5, date_ex_clos)
        writer.write_cell("GARDE", 22, 4, t("denomination"))
        writer.write_cell("GARDE", 26, 3, t("sigle"))
        writer.write_cell("GARDE", 28, 3, t("adresse"))
        writer.write_cell("GARDE", 30, 4, ifu_txt)

    if writer.has_sheet("FICHE R1"):
        writer.write_cell("FICHE R1", 5, 21, int(n("duree_mois", 12) or 12))
        writer.write_cell("FICHE R1", 8, 14, date_ex_du)
        writer.write_cell("FICHE R1", 8, 19, date_ex_au)
        writer.write_cell("FICHE R1", 10, 8, date_arrete)
        writer.write_cell("FICHE R1", 12, 8, t("exercice_prec_clos"))
        writer.write_cell("FICHE R1", 12, 21, int(n("duree_prec", 12) or 12))
        writer.write_cell("FICHE R1", 14, 19, ifu_txt)
        writer.write_cell("FICHE R1", 20, 3, t("denomination"))
        writer.write_cell("FICHE R1", 20, 17, t("sigle"))
        writer.write_cell("FICHE R1", 26, 3, t("adresse"))
        writer.write_cell("FICHE R1", 50, 3, t("signataire"))
        writer.write_cell("FICHE R1", 53, 3, t("qualite_sign"))
        writer.write_cell("FICHE R1", 56, 3, date_sig)

    if writer.has_sheet("FICHE R2"):
        writer.write_cell("FICHE R2", 9, 17, fmt_code2(infos.get("forme_jur_code")))
        writer.write_cell("FICHE R2", 11, 17, t("regime_code"))
        writer.write_cell("FICHE R2", 13, 17, fmt_code2(infos.get("pays_siege_code")))

    log_fn("    Infos entreprise remplies")
