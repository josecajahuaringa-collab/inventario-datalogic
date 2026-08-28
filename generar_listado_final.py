# -*- coding: utf-8 -*-
"""LISTADO FINAL DE INVENTARIO · separado por marca

Parte de INVENTARIO_CORREGIDO.xlsx, que José ya ha repasado a mano.

CÓMO SE DECIDE LA CANTIDAD BUENA (José, 28/08/2026):
  · Si en la columna CORRECCION hay un NÚMERO, ése es el bueno y el final.
  · Si está vacía o lleva texto (las etiquetas viejas tipo «NO ESTABA EN
    IBERDAP» o «FUSIONADA»), vale lo que hay en «Cantidad final», o sea lo
    contado.
  Ojo: la columna mezcla números y texto porque José escribió sus correcciones
  encima de las etiquetas que llevaba el fichero. Por eso se mira si la celda
  es un número, no si está rellena.

CÓMO SE DECIDE LA MARCA:
  · MFILTER  -> el código de sistema de Quiter empieza por «0/MEF»
                (MEFK, MEFA, MEFTE, MEFDF, MEFTF, MEFDE, MEFAD, MEFST, MEFSH, MEFBF)
  · OTRAS    -> el resto: GFI, OTRGFI, OTRCS, OTRELP, FAC, SPCC...
  · Las que no tienen código (no estaban en Iberdap) se clasifican por el
    formato de la referencia: si es de una familia de MFilter (K, A, TE, TF,
    DF, DE, AD, ST, SH seguido de números) va a MFILTER; si no, a otras.

El código de sistema no está en INVENTARIO_CORREGIDO: hay que ir a buscarlo a la
comparativa original, que es donde vive la columna «Articulo sistema».

SALIDA — sin diferencias ni estados, que José ya no los necesita:
  Hoja 1  MFILTER, ordenados POR UBICACIÓN, y al final los que no tienen
          ubicación, para decidir qué hacer con ellos.
  Hoja 2  Todo lo que no es MFILTER.

    python generar_listado_final.py
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

CORREGIDO = Path.home() / "Desktop" / "INVENTARIO_CORREGIDO.xlsx"
DESTINO = Path.home() / "Desktop" / "INVENTARIO_FINAL.xlsx"
# La comparativa original: es la única que trae el código de sistema de Quiter.
ORIGINALES = [
    Path.home() / "Desktop" / "COMPARATIVA_inventario.xlsx",
    Path.home() / "Downloads" / "COMPARATIVA_inventario.xlsx",
]

AZUL, AZUL_OSC, GRIS, ROJO = "10557C", "0B3A5C", "5A6B78", "A03328"

# Familias de MFilter, para las referencias que no traen código de sistema.
# El orden importa: «TE» antes que «T» no haría falta aquí, pero «AD» sí tiene
# que probarse antes que «A», o «AD 1101» acabaría clasificada por la «A».
FAMILIAS_MF = re.compile(r"^(AD|DE|DF|SH|ST|TE|TF|BF|A|K)\s*\d", re.I)


def clave(r) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(r or "").upper())


def es_numero(v) -> bool:
    """La corrección de José. Solo cuenta si la celda ES un número: la columna
    lleva mezclados sus números y las etiquetas de texto del fichero anterior."""
    if v is None or isinstance(v, bool):
        return False
    if isinstance(v, (int, float)):
        return True
    t = str(v).strip().replace(",", ".")
    return bool(t) and re.fullmatch(r"-?\d+(\.\d+)?", t) is not None


def a_numero(v):
    return float(str(v).strip().replace(",", ".")) if not isinstance(v, (int, float)) else float(v)


UBI = re.compile(r"^(\d)([A-Z])(\d)([A-Z])(\d+)$")


def orden_ubicacion(u):
    """Orden natural: el hueco 10 va detrás del 9, no entre el 1 y el 2.
    Las que no siguen el patrón (altillos) al final."""
    m = UBI.match(str(u or "").strip().upper())
    if not m:
        return (1, str(u or "").upper(), 0, "", 0, "", 0)
    return (0, "", int(m.group(1)), m.group(2), int(m.group(3)), m.group(4), int(m.group(5)))


def codigos_de_sistema() -> dict:
    """{referencia normalizada: codigo de sistema} desde la comparativa original."""
    for p in ORIGINALES:
        if not p.exists():
            continue
        ws = load_workbook(p, read_only=True, data_only=True)["Comparativa"]
        cab = [str(c or "").strip() for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
        try:
            i_art = cab.index("Articulo sistema")
        except ValueError:
            continue
        fuera = {}
        for f in ws.iter_rows(min_row=2, values_only=True):
            if f[0] and str(f[i_art] or "").strip():
                fuera[clave(f[0])] = str(f[i_art]).strip()
        if fuera:
            print(f"Códigos de sistema leídos de: {p.name}  ({len(fuera)} referencias)")
            return fuera
    print("AVISO: no encuentro la comparativa original; la marca se decidirá solo por la referencia.")
    return {}


def marca_de(ref: str, cod: str) -> str:
    if cod.upper().startswith(("0/MEF",)) or re.match(r"^\d+/MEF", cod.upper()):
        return "MFILTER"
    if cod:
        return "OTRA"
    return "MFILTER" if FAMILIAS_MF.match(str(ref)) else "OTRA"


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


def main() -> int:
    if not CORREGIDO.exists():
        print(f"No encuentro {CORREGIDO}")
        return 1

    codigos = codigos_de_sistema()
    ws = load_workbook(CORREGIDO, read_only=True, data_only=True)["Listado corregido"]

    arts, corregidas = [], 0
    for f in ws.iter_rows(min_row=2, values_only=True):
        ref = f[0]
        if not ref or str(ref).startswith(("CONFIRMADO", "DIFERENCIAS", "CON STOCK")):
            continue                                   # filas separadoras del fichero anterior
        contado, correccion = f[4], f[7]
        if es_numero(correccion):
            cant, origen = a_numero(correccion), "corregido a mano"
            corregidas += 1
        else:
            cant, origen = (a_numero(contado) if es_numero(contado) else None), "contado"
        cod = codigos.get(clave(ref), "")
        arts.append({"ref": str(ref).strip(), "desc": f[1] or "", "ubicacion": str(f[2] or "").strip(),
                     "cant": cant, "origen": origen, "cod": cod, "marca": marca_de(ref, cod)})

    mf = [a for a in arts if a["marca"] == "MFILTER"]
    otras = [a for a in arts if a["marca"] != "MFILTER"]
    mf_con = sorted([a for a in mf if a["ubicacion"]], key=lambda a: orden_ubicacion(a["ubicacion"]))
    mf_sin = sorted([a for a in mf if not a["ubicacion"]], key=lambda a: a["ref"])
    otras.sort(key=lambda a: (not a["ubicacion"], orden_ubicacion(a["ubicacion"]) if a["ubicacion"] else (), a["ref"]))

    wb = Workbook()
    COLS = ["Referencia", "Descripcion", "Ubicacion", "Cantidad", "De donde sale"]

    # ── Hoja 1 · MFILTER ──
    ws1 = wb.active
    ws1.title = "MFILTER"
    cabecera(ws1, COLS)
    r = 2
    for a in mf_con:
        for i, v in enumerate([a["ref"], a["desc"], a["ubicacion"], a["cant"], a["origen"]], 1):
            ws1.cell(row=r, column=i, value=v)
        if a["origen"] == "corregido a mano":
            ws1.cell(row=r, column=4).font = Font(bold=True, color=AZUL)
        r += 1
    if mf_sin:
        r += 1
        separador(ws1, r, f"SIN UBICACIÓN · {len(mf_sin)} referencias · hay que decidir qué se hace con ellas",
                  ROJO, len(COLS))
        r += 1
        for a in mf_sin:
            for i, v in enumerate([a["ref"], a["desc"], "", a["cant"], a["origen"]], 1):
                ws1.cell(row=r, column=i, value=v)
            r += 1
    for i, w in enumerate([16, 36, 13, 11, 17], 1):
        ws1.column_dimensions[get_column_letter(i)].width = w
    ws1.freeze_panes = "A2"
    ws1.auto_filter.ref = f"A1:E{r - 1}"

    # ── Hoja 2 · otras marcas ──
    ws2 = wb.create_sheet("Otras marcas")
    cabecera(ws2, COLS + ["Codigo de sistema"], color=AZUL_OSC)
    for j, a in enumerate(otras, 2):
        for i, v in enumerate([a["ref"], a["desc"], a["ubicacion"], a["cant"], a["origen"], a["cod"]], 1):
            ws2.cell(row=j, column=i, value=v)
    for i, w in enumerate([18, 36, 13, 11, 17, 18], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:F{len(otras) + 1}"

    wb.save(DESTINO)

    print()
    print(f"Referencias tratadas        : {len(arts)}")
    print(f"  cantidad corregida a mano : {corregidas}")
    print(f"  cantidad = lo contado     : {len(arts) - corregidas}")
    print()
    print(f"HOJA 1 · MFILTER            : {len(mf)}")
    print(f"     con ubicación          : {len(mf_con)}  (ordenadas por ubicación)")
    print(f"     SIN ubicación          : {len(mf_sin)}  (al final, para decidir)")
    print(f"HOJA 2 · otras marcas       : {len(otras)}")
    print()
    print(f"GUARDADO EN: {DESTINO}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
