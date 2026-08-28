# -*- coding: utf-8 -*-
"""Saca las referencias a CERO a su propia hoja, dentro del mismo INVENTARIO_FINAL.xlsx

José: «pon en otra hoja las referencias a 0, para tener el control, y que la hoja 1
se quede con los que tienen stock».

IMPORTANTE — este script NO regenera el fichero desde cero: lo REESCRIBE a partir de
lo que hay ahora mismo en él. José lo ha editado a mano (quitó la columna «De dónde
sale»), así que regenerarlo desde INVENTARIO_CORREGIDO le desharía el cambio. Se
respeta la estructura que tenga el fichero en el momento de ejecutarlo.

Qué hace:
  · Hoja 1 (MFILTER) y hoja 2 (Otras marcas) se quedan SOLO con lo que tiene stock.
  · Hoja nueva «A cero»: todo lo que está a 0, de las dos marcas, con una columna
    que dice de cuál viene.
  · Las que no tienen cantidad NINGUNA (nunca se contaron) no son lo mismo que un
    cero: van en esa misma hoja pero en su propio bloque, para no colarlas como si
    se hubieran contado y hubieran dado cero.
  · Se respeta el bloque «SIN UBICACIÓN» del final de la hoja 1.

    python separar_ceros.py
"""
from __future__ import annotations

import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

FICHERO = Path.home() / "Desktop" / "INVENTARIO_FINAL.xlsx"
AZUL, AZUL_OSC, GRIS, ROJO, AMBAR = "10557C", "0B3A5C", "5A6B78", "A03328", "9A6A00"

UBI = re.compile(r"^(\d)([A-Z])(\d)([A-Z])(\d+)$")


def orden_ubicacion(u):
    m = UBI.match(str(u or "").strip().upper())
    if not m:
        return (1, str(u or "").upper(), 0, "", 0, "", 0)
    return (0, "", int(m.group(1)), m.group(2), int(m.group(3)), m.group(4), int(m.group(5)))


def es_separador(v) -> bool:
    return bool(v) and str(v).strip().upper().startswith(("SIN UBICACI", "CONFIRMADO", "DIFERENCIAS", "CON STOCK"))


def cantidad(v):
    """None = nunca se contó. Es distinto de un 0 contado, y no se pueden mezclar."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    try:
        return float(str(v).replace(",", "."))
    except ValueError:
        return None


def leer(ws):
    """Filas de datos y en qué bloque estaban (con o sin ubicación)."""
    ncols = ws.max_column
    filas, sin_ubi = [], False
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if es_separador(v):
            sin_ubi = True
            continue
        if v in (None, ""):
            continue
        filas.append({"vals": [ws.cell(r, c).value for c in range(1, ncols + 1)],
                      "ref": str(v).strip(),
                      "ubicacion": str(ws.cell(r, 3).value or "").strip(),
                      "cant": cantidad(ws.cell(r, 4).value),
                      "bloque_sin_ubi": sin_ubi})
    return filas, [ws.cell(1, c).value for c in range(1, ncols + 1)]


def cabecera(ws, titulos, color=AZUL):
    for i, t in enumerate(titulos, 1):
        c = ws.cell(row=1, column=i, value=t)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=color)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28


def separador(ws, fila, texto, color, ncols):
    ws.cell(row=fila, column=1, value=texto)
    for c in range(1, ncols + 1):
        cel = ws.cell(row=fila, column=c)
        cel.fill = PatternFill("solid", fgColor=color)
        cel.font = Font(bold=True, color="FFFFFF", size=11)
    ws.row_dimensions[fila].height = 22


def total(ws, fila, texto, n_refs, piezas, ncols, color=AZUL, doble=False):
    """Fila de TOTAL. Va SIEMPRE por debajo del rango del filtro y separada por una
    fila en blanco: si entrara en el autofiltro, al filtrar desaparecería o se
    sumaría a lo filtrado, que es justo lo que no se quiere de un total."""
    ws.cell(row=fila, column=1, value=texto)
    if ncols >= 3:
        ws.cell(row=fila, column=3, value=f"{n_refs} ref.")
    ws.cell(row=fila, column=4 if ncols >= 4 else ncols, value=piezas)
    for c in range(1, ncols + 1):
        cel = ws.cell(row=fila, column=c)
        cel.fill = PatternFill("solid", fgColor=color)
        cel.font = Font(bold=True, color="FFFFFF", size=12 if doble else 11)
    ws.row_dimensions[fila].height = 26 if doble else 22


def anchos(ws, ws_orig=None, extra=None):
    base = [16, 36, 13, 11, 18, 18]
    for i, w in enumerate(base[:ws.max_column], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    if extra:
        for i, w in extra.items():
            ws.column_dimensions[get_column_letter(i)].width = w


def main() -> int:
    if not FICHERO.exists():
        print(f"No encuentro {FICHERO}")
        return 1

    wb_in = load_workbook(FICHERO, data_only=True)
    if "A cero" in wb_in.sheetnames:
        print("El fichero YA tiene la hoja «A cero». No hago nada para no duplicarla.")
        return 1

    nombres = wb_in.sheetnames
    h_mf, h_ot = nombres[0], (nombres[1] if len(nombres) > 1 else None)
    mf, cab_mf = leer(wb_in[h_mf])
    ot, cab_ot = (leer(wb_in[h_ot]) if h_ot else ([], cab_mf))

    # Copia de seguridad antes de tocar nada: es un fichero que José ha editado a mano
    copia = FICHERO.with_name(f"{FICHERO.stem}_copia_{datetime.now():%Y%m%d_%H%M}.xlsx")
    shutil.copy2(FICHERO, copia)

    def parte(filas):
        con = [f for f in filas if f["cant"] not in (None,) and f["cant"] != 0]
        cero = [f for f in filas if f["cant"] == 0]
        nada = [f for f in filas if f["cant"] is None]
        return con, cero, nada

    mf_con, mf_cero, mf_nada = parte(mf)
    ot_con, ot_cero, ot_nada = parte(ot)

    wb = Workbook()

    # ── Hoja 1 · MFILTER con stock ──
    ws1 = wb.active
    ws1.title = h_mf
    cabecera(ws1, cab_mf)
    con_ubi = sorted([f for f in mf_con if f["ubicacion"]], key=lambda f: orden_ubicacion(f["ubicacion"]))
    sin_ubi = sorted([f for f in mf_con if not f["ubicacion"]], key=lambda f: f["ref"])
    r = 2
    for f in con_ubi:
        for i, v in enumerate(f["vals"], 1):
            ws1.cell(row=r, column=i, value=v)
        r += 1
    if sin_ubi:
        r += 1
        separador(ws1, r, f"SIN UBICACIÓN · {len(sin_ubi)} referencias · hay que decidir qué se hace con ellas",
                  ROJO, len(cab_mf))
        r += 1
        for f in sin_ubi:
            for i, v in enumerate(f["vals"], 1):
                ws1.cell(row=r, column=i, value=v)
            r += 1
    anchos(ws1)
    ws1.freeze_panes = "A2"
    ws1.auto_filter.ref = f"A1:{get_column_letter(len(cab_mf))}{r - 1}"
    _fin_mf = r + 1
    total(ws1, _fin_mf, f"TOTAL {h_mf} con stock",
          len(mf_con), sum(f["cant"] for f in mf_con), len(cab_mf))

    # ── Hoja 2 · otras marcas con stock ──
    if h_ot:
        ws2 = wb.create_sheet(h_ot)
        cabecera(ws2, cab_ot, color=AZUL_OSC)
        for j, f in enumerate(sorted(ot_con, key=lambda x: (not x["ubicacion"], orden_ubicacion(x["ubicacion"]))), 2):
            for i, v in enumerate(f["vals"], 1):
                ws2.cell(row=j, column=i, value=v)
        anchos(ws2)
        ws2.freeze_panes = "A2"
        ws2.auto_filter.ref = f"A1:{get_column_letter(len(cab_ot))}{len(ot_con) + 1}"
        total(ws2, len(ot_con) + 3, f"TOTAL {h_ot} con stock",
              len(ot_con), sum(f["cant"] for f in ot_con), len(cab_ot), color=AZUL_OSC)

    # ── Hoja 3 · a cero ──
    ws3 = wb.create_sheet("A cero")
    cab3 = ["Referencia", "Descripcion", "Ubicacion", "Cantidad", "Marca"]
    cabecera(ws3, cab3, color=GRIS)
    r = 2
    ceros = ([(f, "MFILTER") for f in mf_cero] + [(f, "Otra marca") for f in ot_cero])
    ceros.sort(key=lambda x: (x[1] != "MFILTER", not x[0]["ubicacion"], orden_ubicacion(x[0]["ubicacion"])))
    for f, marca in ceros:
        for i, v in enumerate([f["ref"], f["vals"][1], f["ubicacion"], 0, marca], 1):
            ws3.cell(row=r, column=i, value=v)
        r += 1
    nadas = ([(f, "MFILTER") for f in mf_nada] + [(f, "Otra marca") for f in ot_nada])
    if nadas:
        r += 1
        separador(ws3, r, f"SIN CONTAR · {len(nadas)} referencias · no es que dieran cero: es que nunca se contaron",
                  AMBAR, len(cab3))
        r += 1
        for f, marca in sorted(nadas, key=lambda x: orden_ubicacion(x[0]["ubicacion"])):
            for i, v in enumerate([f["ref"], f["vals"][1], f["ubicacion"], None, marca], 1):
                ws3.cell(row=r, column=i, value=v)
            r += 1
    anchos(ws3)
    ws3.freeze_panes = "A2"
    ws3.auto_filter.ref = f"A1:E{r - 1}"
    total(ws3, r + 1, "TOTAL a cero (no suman piezas)", len(ceros), 0, len(cab3), color=GRIS)

    # ── EL TOTAL DE TODO, al pie de la hoja 1, que es la que se abre ──
    # Se cuenta cada referencia UNA vez: las de cero y las sin contar estan fuera
    # de las hojas de stock, asi que no hay riesgo de contarlas dos veces.
    n_ref = len(mf_con) + len(ot_con) + len(ceros) + len(nadas)
    n_pz = sum(f["cant"] for f in mf_con) + sum(f["cant"] for f in ot_con)
    total(ws1, _fin_mf + 1, f"+ {h_ot} con stock" if h_ot else "",
          len(ot_con), sum(f["cant"] for f in ot_con), len(cab_mf), color=AZUL_OSC)
    total(ws1, _fin_mf + 2, f"+ a cero ({len(ceros)}) y sin contar ({len(nadas)})",
          len(ceros) + len(nadas), 0, len(cab_mf), color=GRIS)
    total(ws1, _fin_mf + 4, "TOTAL GENERAL · todas las referencias del inventario",
          n_ref, n_pz, len(cab_mf), color="1F7A6B", doble=True)

    wb.save(FICHERO)

    print(f"Copia de seguridad: {copia.name}")
    print()
    print(f"HOJA «{h_mf}» · solo con stock : {len(mf_con)}   ({len(con_ubi)} con ubicación + {len(sin_ubi)} sin)")
    if h_ot:
        print(f"HOJA «{h_ot}» · solo con stock : {len(ot_con)}")
    print(f"HOJA «A cero»                  : {len(ceros)} a cero"
          + (f" + {len(nadas)} sin contar" if nadas else ""))
    print()
    print(f"TOTAL GENERAL: {len(mf_con) + len(ot_con) + len(ceros) + len(nadas)} referencias"
          f"  ·  {sum(f['cant'] for f in mf_con) + sum(f['cant'] for f in ot_con):.0f} piezas en stock")
    print()
    print(f"ACTUALIZADO: {FICHERO}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
