# -*- coding: utf-8 -*-
"""Deja UN total por hoja, el de esa hoja.

José: «pero el total de la hoja más que nada». La versión anterior apilaba cuatro
filas al pie de la hoja 1 (el suyo, el de otras marcas, el de los ceros y el
general) y eso se lee peor que un solo número. Ahora:

  · Cada hoja termina con SU total, en verde y grande: referencias y piezas.
  · La hoja 1 lleva además, debajo y en gris pequeño, el total de las tres hojas
    juntas, por si hace falta el dato de todo el inventario de una vez.

Se puede ejecutar las veces que haga falta: borra los totales que hubiera antes
en vez de ir añadiendo unos debajo de otros.

    python arreglar_totales.py
"""
from __future__ import annotations

import shutil
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

FICHERO = Path.home() / "Desktop" / "INVENTARIO_FINAL.xlsx"
VERDE, GRIS = "1F7A6B", "8595A2"
MARCAS_TOTAL = ("TOTAL", "+ ")


def es_total(v) -> bool:
    return bool(v) and str(v).strip().upper().startswith(MARCAS_TOTAL)


def es_separador(v) -> bool:
    return bool(v) and str(v).strip().upper().startswith(("SIN UBICACI", "SIN CONTAR"))


def limpia_totales(ws) -> None:
    """Fuera los totales anteriores, para poder reejecutar sin apilar."""
    for r in range(ws.max_row, 1, -1):
        if es_total(ws.cell(r, 1).value):
            for c in range(1, ws.max_column + 1):
                cel = ws.cell(r, c)
                cel.value = None
                cel.fill = PatternFill(fill_type=None)
                cel.font = Font()


def ultima_fila_con_datos(ws) -> int:
    for r in range(ws.max_row, 1, -1):
        if any(ws.cell(r, c).value not in (None, "") for c in range(1, ws.max_column + 1)):
            return r
    return 1


def cuenta(ws):
    """Referencias y piezas de la hoja. Se saltan separadores y filas de total."""
    refs = piezas = 0
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if v in (None, "") or es_separador(v) or es_total(v):
            continue
        refs += 1
        c = ws.cell(r, 4).value
        if isinstance(c, (int, float)):
            piezas += c
    return refs, piezas


def pinta(ws, fila, texto, refs, piezas, color, grande):
    ws.cell(row=fila, column=1, value=texto)
    ws.cell(row=fila, column=3, value=f"{refs} ref.")
    ws.cell(row=fila, column=4, value=piezas)
    for c in range(1, ws.max_column + 1):
        cel = ws.cell(row=fila, column=c)
        cel.fill = PatternFill("solid", fgColor=color)
        cel.font = Font(bold=True, color="FFFFFF", size=13 if grande else 10)
        cel.alignment = Alignment(vertical="center")
    ws.row_dimensions[fila].height = 30 if grande else 19


def main() -> int:
    if not FICHERO.exists():
        print(f"No encuentro {FICHERO}")
        return 1

    shutil.copy2(FICHERO, FICHERO.with_name(f"{FICHERO.stem}_copia_{datetime.now():%Y%m%d_%H%M}.xlsx"))
    wb = load_workbook(FICHERO)

    gran_refs = gran_piezas = 0
    for nombre in wb.sheetnames:
        ws = wb[nombre]
        limpia_totales(ws)
        refs, piezas = cuenta(ws)
        gran_refs += refs
        gran_piezas += piezas
        fila = ultima_fila_con_datos(ws) + 2
        pinta(ws, fila, f"TOTAL {nombre}", refs, piezas, VERDE, grande=True)
        print(f"  {nombre:<16} {refs:>4} referencias   {piezas:>7,.0f} piezas".replace(",", "."))
        if nombre == wb.sheetnames[0]:
            primera, fila_primera = ws, fila

    # El total de todo, discreto, debajo del de la hoja 1
    pinta(primera, fila_primera + 1, "(las tres hojas juntas)", gran_refs, gran_piezas, GRIS, grande=False)

    wb.save(FICHERO)
    print()
    print(f"  {'TODO JUNTO':<16} {gran_refs:>4} referencias   {gran_piezas:>7,.0f} piezas".replace(",", "."))
    print()
    print(f"ACTUALIZADO: {FICHERO}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
