from pathlib import Path
from typing import Any, Protocol


class WorkbookWriter(Protocol):
    """Port d'écriture vers un classeur DGI (.xlsm), indépendant de l'OS."""

    def has_sheet(self, nom: str) -> bool:
        """Retourne True si l'onglet existe (insensible à la casse/espaces)."""
        ...

    def has_formula(self, nom_feuille: str, row: int, col: int) -> bool:
        """Retourne True si la cellule cible contient une formule native."""
        ...

    def max_row(self, nom_feuille: str) -> int:
        """Retourne le nombre maximal de lignes de l'onglet."""
        ...

    def read_cell(self, nom_feuille: str, row: int, col: int) -> Any:
        """Lit la valeur actuelle (ou patchée) d'une cellule."""
        ...

    def write_cell(
        self,
        nom_feuille: str,
        row: int,
        col: int,
        valeur: Any,
        *,
        allow_zero: bool = False,
    ) -> bool:
        """Écrit une valeur sans formule; allow_zero réserve l'écriture du zéro aux corrections."""
        ...

    def save(self, output_path: Path) -> Path:
        """Enregistre le classeur final et retourne son chemin."""
        ...
