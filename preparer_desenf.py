#!/usr/bin/env python3
"""
Prépare desenf.xlsx pour LibreOffice Calc (sans macros VBA).

- Supprime le VBA (save .xlsx)
- Efface les formules de calcul sur la feuille « Vierge » (recalcul Python)

Usage :
    python preparer_desenf.py
    python preparer_desenf.py Fichiers/Desenfumage/desenf.xlsm -o Fichiers/Desenfumage/desenf.xlsx
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import List, Tuple

from openpyxl import load_workbook
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

NOM_FEUILLE_MODELE = "Vierge"

_CELLULES: List[str] = [
    "D20", "G20", "D26", "G26", "D31", "D32", "G32",
    "D36", "D37", "D38", "D41", "E41", "D42", "D43", "D44", "D45",
    "D47", "D48", "F15", "C50", "C60", "E24", "E25", "E29", "E31",
]
for _col in ("D", "E", "F"):
    for _row in range(53, 59):
        _CELLULES.append(f"{_col}{_row}")
for _col in ("D", "E", "F"):
    for _row in range(63, 77):
        _CELLULES.append(f"{_col}{_row}")
for _col in ("H", "I", "J", "K", "L", "M", "N", "O", "P"):
    for _row in (67, 72, 74, 76):
        _CELLULES.append(f"{_col}{_row}")
for _row in range(1, 121):
    _CELLULES.append(f"A{_row}")

CELLULES_FORMULES: Tuple[str, ...] = tuple(dict.fromkeys(_CELLULES))


class ErreurPreparation(Exception):
    pass


def exiger_feuille(classeur: Workbook, nom: str) -> Worksheet:
    if nom not in classeur.sheetnames:
        raise ErreurPreparation(f"Feuille « {nom} » introuvable.")
    return classeur[nom]


def effacer_formules_feuille(feuille: Worksheet) -> int:
    compteur = 0
    for coord in CELLULES_FORMULES:
        cell = feuille[coord]
        if isinstance(cell.value, str) and cell.value.startswith("="):
            cell.value = None
            compteur += 1
    return compteur


def preparer_desenf(chemin_entree: Path, chemin_sortie: Path) -> dict:
    if not chemin_entree.is_file():
        raise ErreurPreparation(f"Source introuvable : {chemin_entree}")

    wb = load_workbook(chemin_entree, keep_vba=False, data_only=False)
    try:
        modele = exiger_feuille(wb, NOM_FEUILLE_MODELE)
        nb = effacer_formules_feuille(modele)

        for nom in wb.sheetnames:
            if nom == NOM_FEUILLE_MODELE:
                continue
            if nom in ("Initialisation", "Recapitulation"):
                continue
            nb += effacer_formules_feuille(wb[nom])

        if chemin_sortie.suffix.lower() != ".xlsx":
            chemin_sortie = chemin_sortie.with_suffix(".xlsx")
        wb.save(chemin_sortie)
        return {"sortie": str(chemin_sortie.resolve()), "formules_effacees": nb}
    finally:
        wb.close()


def main(argv: List[str] | None = None) -> int:
    base = Path(__file__).resolve().parent
    p = argparse.ArgumentParser(description="Prépare desenf.xlsx pour LibreOffice.")
    p.add_argument("entree", type=Path, nargs="?", default=base / "desenf.xlsm")
    p.add_argument("-o", "--output", type=Path, default=base / "desenf.xlsx")
    args = p.parse_args(argv)
    try:
        r = preparer_desenf(args.entree.resolve(), args.output.resolve())
        print(f"Créé : {r['sortie']}")
        print(f"Formules effacées : {r['formules_effacees']}")
        return 0
    except ErreurPreparation as exc:
        print(f"Erreur : {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
