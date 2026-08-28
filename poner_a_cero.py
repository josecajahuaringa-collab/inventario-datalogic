# -*- coding: utf-8 -*-
"""Pone referencias a CERO y las pasa a la hoja «A cero» de INVENTARIO_FINAL.xlsx

José va comprobando en el almacén y cuando no encuentra algo hay que bajarlo a
cero. Que quede a 0 en la hoja de stock no basta: la hoja 1 es «lo que hay», así
que la referencia tiene que MUDARSE a la hoja de ceros, y los totales rehacerse.

    python poner_a_cero.py DF3571 DF3573
    python poner_a_cero.py            (usa la lista de PENDIENTES de abajo)

Las referencias se buscan ignorando espacios, guiones y mayúsculas, para poder
teclearlas como salgan.
"""
from __future__ import annotations

import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

FICHERO = Path.home() / "Desktop" / "INVENTARIO_FINAL.xlsx"
COPIAS = Path(__file__).parent / "copias"     # fuera del Escritorio, a proposito
HOJA_CERO = "A cero"
VERDE, GRIS, AMBAR = "1F7A6B", "8595A2", "9A6A00"

# No encontradas en el almacén el 28/08/2026
PENDIENTES = ["DF3571", "DF3573"]


def clave(r) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(r or "").upper())


def es_total(v) -> bool:
    return bool(v) and str(v).strip().upper().startswith(("TOTAL", "(LAS TRES", "+ "))


def es_separador(v) -> bool:
    return bool(v) and str(v).strip().upper().startswith(("SIN UBICACI", "SIN CONTAR"))


def limpiar(ws, fila):
    for c in range(1, ws.max_column + 1):
        cel = ws.cell(fila, c)
        cel.value = None
        cel.fill = PatternFill(fill_type=None)
        cel.font = Font()


def ultima_con_datos(ws) -> int:
    for r in range(ws.max_row, 1, -1):
        if any(ws.cell(r, c).value not in (None, "") for c in range(1, ws.max_column + 1)):
            return r
    return 1


def pinta_total(ws, fila, texto, refs, piezas, color, grande):
    ws.cell(row=fila, column=1, value=texto)
    ws.cell(row=fila, column=3, value=f"{refs} ref.")
    ws.cell(row=fila, column=4, value=piezas)
    for c in range(1, ws.max_column + 1):
        cel = ws.cell(row=fila, column=c)
        cel.fill = PatternFill("solid", fgColor=color)
        cel.font = Font(bold=True, color="FFFFFF", size=13 if grande else 10)
        cel.alignment = Alignment(vertical="center")
    ws.row_dimensions[fila].height = 30 if grande else 19


def cuenta(ws):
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


def main(argv) -> int:
    objetivo = {clave(x) for x in (argv or PENDIENTES)}
    if not FICHERO.exists():
        print(f"No encuentro {FICHERO}")
        return 1

    # La copia de seguridad NO va al Escritorio: se queda en la carpeta del proyecto.
    # Jose se quejo —con razon— de acabar con el Escritorio lleno de ficheros. Sigue
    # habiendo red de seguridad, pero sin ensuciarle la mesa de trabajo.
    COPIAS.mkdir(parents=True, exist_ok=True)
    shutil.copy2(FICHERO, COPIAS / f"{FICHERO.stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    wb = load_workbook(FICHERO)
    if HOJA_CERO not in wb.sheetnames:
        print(f"No hay hoja «{HOJA_CERO}»")
        return 1

    # ── Sacarlas de las hojas de stock ──
    movidas, no_vistas = [], set(objetivo)
    for nombre in wb.sheetnames:
        if nombre == HOJA_CERO:
            continue
        ws = wb[nombre]
        for r in range(ws.max_row, 1, -1):
            v = ws.cell(r, 1).value
            if not v or es_total(v) or es_separador(v):
                continue
            if clave(v) in objetivo:
                movidas.append({"ref": str(v).strip(), "desc": ws.cell(r, 2).value,
                                "ubic": ws.cell(r, 3).value, "antes": ws.cell(r, 4).value,
                                "marca": "MFILTER" if nombre.upper().startswith("MFILTER") else "Otra marca"})
                no_vistas.discard(clave(v))
                ws.delete_rows(r)

    if not movidas:
        print("No he encontrado ninguna de esas referencias en las hojas de stock.")
        return 1

    # ── Meterlas en «A cero», antes del bloque SIN CONTAR ──
    ws0 = wb[HOJA_CERO]
    for r in range(ws0.max_row, 1, -1):
        if es_total(ws0.cell(r, 1).value):
            limpiar(ws0, r)
    corte = next((r for r in range(2, ws0.max_row + 1)
                  if es_separador(ws0.cell(r, 1).value)), ws0.max_row + 1)
    for m in sorted(movidas, key=lambda x: x["ref"]):
        ws0.insert_rows(corte)
        for i, v in enumerate([m["ref"], m["desc"], m["ubic"], 0, m["marca"]], 1):
            ws0.cell(row=corte, column=i, value=v)
        ws0.cell(row=corte, column=4).font = Font(bold=True, color=AMBAR)
        corte += 1

    # ── Quitar el bloque «SIN UBICACIÓN» de la hoja 1 si se ha quedado vacío ──
    ws1 = wb[wb.sheetnames[0]]
    for r in range(ws1.max_row, 1, -1):
        if es_separador(ws1.cell(r, 1).value):
            siguiente = ws1.cell(r + 1, 1).value
            if not siguiente or es_total(siguiente):
                ws1.delete_rows(r)

    # ── Totales otra vez ──
    gran_refs = gran_piezas = 0
    primera = fila_primera = None
    for nombre in wb.sheetnames:
        ws = wb[nombre]
        for r in range(ws.max_row, 1, -1):
            if es_total(ws.cell(r, 1).value):
                limpiar(ws, r)
        refs, piezas = cuenta(ws)
        gran_refs += refs
        gran_piezas += piezas
        fila = ultima_con_datos(ws) + 2
        pinta_total(ws, fila, f"TOTAL {nombre}", refs, piezas, VERDE, True)
        if primera is None:
            primera, fila_primera = ws, fila
        print(f"  {nombre:<16} {refs:>4} referencias   {piezas:>7,.0f} piezas".replace(",", "."))
    pinta_total(primera, fila_primera + 1, "(las tres hojas juntas)", gran_refs, gran_piezas, GRIS, False)

    wb.save(FICHERO)
    print()
    for m in movidas:
        print(f"  A CERO: {m['ref']:<12} tenía {m['antes']}  ->  0   (movida a «{HOJA_CERO}»)")
    if no_vistas:
        print(f"  NO ENCONTRADAS EN EL FICHERO: {', '.join(sorted(no_vistas))}")
    print()
    print(f"  {'TODO JUNTO':<16} {gran_refs:>4} referencias   {gran_piezas:>7,.0f} piezas".replace(",", "."))
    print(f"ACTUALIZADO: {FICHERO}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
