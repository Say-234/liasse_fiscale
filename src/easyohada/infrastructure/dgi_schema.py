from __future__ import annotations

import hashlib
import json
import re
from collections.abc import Iterable
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Literal

import openpyxl

@dataclass(frozen=True)
class ChampDGI:
    code_tableau: str
    code_ligne: str
    ref_syscohada: str | None
    libelle_ligne: str
    libelle_colonne: str
    code_champ: str
    onglet_declare: str
    cellule_declare: str | None
    onglet_reel: str
    cellule_reelle: str | None

    @property
    def onglet(self) -> str:
        return self.onglet_reel

    @property
    def cellule(self) -> str | None:
        return self.cellule_reelle

@dataclass(frozen=True)
class TableauDGI:
    code: str
    titre: str
    type_: Literal["Fixe", "Variable"]
    onglet: str
    premiere_cellule: str
    derniere_cellule: str | None
    champs: tuple[ChampDGI, ...]

class SchemaDGI:
    def __init__(self, tableaux: Iterable[TableauDGI], source_hash: str | None = None):
        self.tableaux = tuple(tableaux)
        self.source_hash = source_hash
        self._cache_par_ref: dict[tuple[str, str], ChampDGI] = {}
        self._indexer()

    def _indexer(self) -> None:
        for t in self.tableaux:
            for c in t.champs:
                if c.ref_syscohada:
                    # On indexe par REF et par colonne (ex: "AD", "NET")
                    self._cache_par_ref[(c.ref_syscohada, c.libelle_colonne)] = c

    @classmethod
    def depuis_classeur(cls, path: Path) -> SchemaDGI:
        # data_only=True pour lire les coordonnées calculées (ADDRESS, etc.)
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        # data_only=False pour inspecter les formules d'alias
        wb_formulas = openpyxl.load_workbook(path, read_only=True, data_only=False)
        
        # Calcul du hash
        sha256_hash = hashlib.sha256()
        with open(path, "rb") as f:
            for byte_block in iter(lambda: f.read(4096), b""):
                sha256_hash.update(byte_block)
        source_hash = sha256_hash.hexdigest()

        # 1. Lecture des tableaux
        ws_tableaux = wb["tableaux"]
        header_row_idx = 27
        tableaux_dict: dict[str, dict[str, Any]] = {}
        
        for row in ws_tableaux.iter_rows(min_row=header_row_idx + 1, values_only=True):
            code = str(row[0]) if row[0] else None
            if not code or not code.startswith("NO_"):
                continue
            
            tableaux_dict[code] = {
                "code": code,
                "titre": str(row[1]),
                "type_": str(row[2]),
                "onglet": str(row[3]),
                "premiere_cellule": str(row[4]),
                "derniere_cellule": str(row[5]) if row[5] else None,
                "champs": []
            }

        # 2. Lecture des champs fixes
        ws_fixes = wb["champs fixes"]
        header_row_fixes = 28
        for row in ws_fixes.iter_rows(min_row=header_row_fixes + 1, values_only=True):
            code_t = str(row[0]) if row[0] else None
            if not code_t or code_t not in tableaux_dict:
                continue
            
            code_ligne = str(row[1])
            ref = cls._extraire_ref(code_t, code_ligne)
            
            onglet_declare = tableaux_dict[code_t]["onglet"]
            cellule_declare = str(row[7]) if row[7] else None
            
            if cellule_declare:
                onglet_reel, cellule_reelle = cls._resoudre_alias(wb_formulas, onglet_declare, cellule_declare)
            else:
                onglet_reel, cellule_reelle = onglet_declare, None

            champ = ChampDGI(
                code_tableau=code_t,
                code_ligne=code_ligne,
                ref_syscohada=ref,
                libelle_ligne=str(row[2]),
                libelle_colonne=str(row[3]),
                code_champ=str(row[4]),
                onglet_declare=onglet_declare,
                cellule_declare=cellule_declare,
                onglet_reel=onglet_reel,
                cellule_reelle=cellule_reelle
            )
            tableaux_dict[code_t]["champs"].append(champ)

        # 3. Lecture des champs variables
        ws_vars = wb["champs variables"]
        header_row_vars = 24
        for row in ws_vars.iter_rows(min_row=header_row_vars + 1, values_only=True):
            code_t = str(row[0]) if row[0] else None
            if not code_t or code_t not in tableaux_dict:
                continue
            
            code_champ = str(row[2])
            onglet_declare = tableaux_dict[code_t]["onglet"]
            cellule_declare = str(row[4]) if row[4] else None
            
            if cellule_declare:
                onglet_reel, cellule_reelle = cls._resoudre_alias(wb_formulas, onglet_declare, cellule_declare)
            else:
                onglet_reel, cellule_reelle = onglet_declare, None

            champ = ChampDGI(
                code_tableau=code_t,
                code_ligne=code_t + "_" + code_champ,
                ref_syscohada=None,
                libelle_ligne=str(row[1]),
                libelle_colonne=str(row[1]),
                code_champ=code_champ,
                onglet_declare=onglet_declare,
                cellule_declare=cellule_declare,
                onglet_reel=onglet_reel,
                cellule_reelle=cellule_reelle
            )
            tableaux_dict[code_t]["champs"].append(champ)

        wb.close()
        wb_formulas.close()

        final_tableaux = []
        for t_data in tableaux_dict.values():
            final_tableaux.append(TableauDGI(
                code=t_data["code"],
                titre=t_data["titre"],
                type_=t_data["type_"],
                onglet=t_data["onglet"],
                premiere_cellule=t_data["premiere_cellule"],
                derniere_cellule=t_data["derniere_cellule"],
                champs=tuple(t_data["champs"])
            ))

        return SchemaDGI(final_tableaux, source_hash)

    @staticmethod
    def _resoudre_alias(wb_formulas: openpyxl.Workbook, onglet: str, cellule: str, vus: set[tuple[str, str]] | None = None) -> tuple[str, str]:
        if vus is None:
            vus = set()
        
        cle = (onglet, cellule)
        if cle in vus:
            return cle
        vus.add(cle)

        if onglet not in wb_formulas.sheetnames:
            return cle
        
        ws = wb_formulas[onglet]
        try:
            valeur = ws[cellule].value
        except (ValueError, IndexError, KeyError):
            return cle
            
        if not isinstance(valeur, str) or not valeur.startswith("="):
            return cle
        
        # Regex pour alias pur : =FEUILLE!CELLULE ou ='FEUILLE'!CELLULE
        match = re.match(r"^='?([^'!]+)'?!(\$?[A-Z]+\$?[0-9]+)$", valeur)
        if match:
            nouvel_onglet = match.group(1).replace("'", "")
            nouvelle_cellule = match.group(2).replace("$", "")
            return SchemaDGI._resoudre_alias(wb_formulas, nouvel_onglet, nouvelle_cellule, vus)
        
        return cle

    @staticmethod
    def _extraire_ref(code_tableau: str, code_ligne: str) -> str | None:
        """
        Extrait le REF SYSCOHADA (ex: 'AD') depuis le code ligne (ex: 'NO_ACTIF_AD').
        """
        if not code_ligne.startswith(code_tableau + "_"):
            return None
        
        suffixe = code_ligne[len(code_tableau) + 1:]
        if "_" in suffixe:
            return None
            
        if 1 <= len(suffixe) <= 4 and suffixe.isalnum():
            return suffixe.upper()
            
        return None

    def to_json(self, path: Path) -> None:
        data = {
            "source_hash": self.source_hash,
            "tableaux": [asdict(t) for t in self.tableaux]
        }
        path.parent.mkdir(parents=True, exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

    @classmethod
    def depuis_json(cls, path: Path) -> SchemaDGI:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        
        tableaux = []
        for t_data in data["tableaux"]:
            champs = [ChampDGI(**c) for c in t_data["champs"]]
            t_data["champs"] = tuple(champs)
            tableaux.append(TableauDGI(**t_data))
            
        return SchemaDGI(tableaux, data.get("source_hash"))

    def par_ref(self, ref: str, colonne: str) -> ChampDGI | None:
        return self._cache_par_ref.get((ref.upper(), colonne.upper()))

    def cellules_a_formule(self, path_classeur: Path) -> set[tuple[str, str]]:
        wb = openpyxl.load_workbook(path_classeur, read_only=True, data_only=False)
        result = set()
        onglets = {t.onglet for t in self.tableaux}
        for onglet in onglets:
            if onglet not in wb.sheetnames:
                continue
            ws = wb[onglet]
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str) and cell.value.startswith("="):
                        result.add((onglet, cell.coordinate))
        wb.close()
        return result
