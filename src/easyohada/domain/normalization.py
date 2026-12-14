from __future__ import annotations

import datetime as dt
from difflib import SequenceMatcher, get_close_matches
from typing import Any


def col_num(lettre: str) -> int:
    lettre = lettre.upper().strip()
    n = 0
    for c in lettre:
        n = n * 26 + (ord(c) - ord("A") + 1)
    return n


def normaliser(texte: Any) -> str:
    if texte is None:
        return ""
    s = str(texte).lower().strip()
    for ch in ["\n", "\r", "\xa0", "\t"]:
        s = s.replace(ch, " ")
    while "  " in s:
        s = s.replace("  ", " ")
    return s.strip()


def lire_signe_libelle_dgi(libelle: str | None) -> str:
    if not libelle:
        return ""
    s = str(libelle).strip()
    if s.startswith("- ") or s.startswith("-  "):
        return "-"
    if s.startswith("+ ") or s.startswith("+  "):
        return "+"
    return ""


def appliquer_signe(
    valeur: Any,
    signe_ohada: str,
    signe_dgi_col: str,
    signe_dgi_lbl: str,
) -> Any:
    """Calcule la valeur finale à écrire (0 -> None ; priorité à signe_ohada)."""
    if valeur is None:
        return None
    try:
        v = float(valeur)
    except (TypeError, ValueError):
        return valeur

    if v == 0:
        return None

    if signe_ohada == "-":
        return -abs(v)
    if signe_ohada == "+":
        return abs(v)

    signe_dgi = signe_dgi_col or signe_dgi_lbl
    if signe_dgi == "-":
        return -abs(v)
    if signe_dgi == "+":
        return abs(v)
    if signe_dgi == "inv":
        return -v
    return v


def chercher_entry(
    ref_dgi: str | None,
    lbl_dgi: str | None,
    idx_ref: dict[str, Any],
    idx_lbl: dict[str, Any],
    seuil: float = 0.72,
) -> tuple[Any, str | None, float | None]:
    """Cascade d'appariement : REF exact > libellé exact > fuzzy (>3 car.)."""
    if ref_dgi and ref_dgi in idx_ref:
        return idx_ref[ref_dgi], "ref", None
    if lbl_dgi and lbl_dgi in idx_lbl:
        return idx_lbl[lbl_dgi], "exact", None
    if lbl_dgi and len(lbl_dgi) > 3:
        matches = get_close_matches(lbl_dgi, list(idx_lbl.keys()), n=1, cutoff=seuil)
        if matches:
            score = SequenceMatcher(None, lbl_dgi, matches[0]).ratio()
            return idx_lbl[matches[0]], "fuzzy", score
    return None, None, None


def normaliser_note_ref(valeur_brute: Any) -> str | None:
    if valeur_brute is None:
        return None
    if isinstance(valeur_brute, float) and valeur_brute.is_integer():
        valeur_brute = int(valeur_brute)
    s = str(valeur_brute).strip()
    return s or None


def formater_date_dgi(v: Any) -> str | None:
    if v is None or v == "":
        return None
    dt_obj: dt.datetime | None = None
    if isinstance(v, dt.datetime):
        dt_obj = v
    else:
        s = str(v).strip()
        if not s or s.lower() in ("néant", "neant", "none"):
            return None
        for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
            try:
                dt_obj = dt.datetime.strptime(s, fmt)
                break
            except ValueError:
                continue
    return dt_obj.strftime("%d/%m/%Y") if dt_obj else None
