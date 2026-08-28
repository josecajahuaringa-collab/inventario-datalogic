# -*- coding: utf-8 -*-
"""LISTADO CORREGIDO DE INVENTARIO · a partir de COMPARATIVA_inventario.xlsx

José revisó a mano la comparativa y añadió la columna «CONTEO REVISADO» más 14
filas nuevas al final. Este script funde todo y saca el listado definitivo.

REGLAS (acordadas con José el 27/08/2026):
  · Las referencias van SIN ESPACIOS: «K 721» -> «K721». Los guiones se respetan.
  · Al comparar referencias se ignoran espacios, guiones y mayúsculas, porque las
    14 que añadió a mano estaban escritas sin espacio y 12 de ellas YA EXISTÍAN.
    Sin esa normalización se habrían colado 12 duplicados.
  · Donde hay CONTEO REVISADO, ése es el bueno y la fila queda CONFIRMADA.
  · Se quita la columna de códigos de barras.
  · Casos decididos por José uno a uno:
        K7116  -> vale su ubicación (3D4D4), no la del listado
        K9018  -> vale la suya (3D4B2) y sus 3 unidades
        K756   -> 19 en 3E1B4 + 1 en 3E2B4 = 20, y queda marcada REVISAR

ORDEN DE LA HOJA 1 (es el orden en que José va a trabajar):
  1. CONFIRMADO            — lo que ya está claro
  2. DIFERENCIAS           — ORDENADAS POR UBICACIÓN, para recorrer el pasillo
                             en orden en vez de ir dando saltos por el almacén
  3. CON STOCK SIN UBICACIÓN

HOJA 2: referencias sin ubicación y, al lado, los HUECOS libres de cada estantería
(si hay 3B1A1 y 3B1A3 pero no el A2, ese A2 sale como hueco) para ir a mirarlos.

    python generar_listado_corregido.py
"""
from __future__ import annotations

import re
import sys
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ORIGEN = Path.home() / "Desktop" / "COMPARATIVA_inventario.xlsx"
DESTINO = Path.home() / "Desktop" / "INVENTARIO_CORREGIDO.xlsx"

AZUL, AZUL_OSC = "10557C", "0B3A5C"
VERDE, AMBAR, ROJO, GRIS = "1F7A6B", "9A6A00", "A03328", "5A6B78"

# Decisiones de José sobre las referencias que estaban duplicadas con conflicto
DECISIONES = {
    "K7116": {"ubicacion": "3D4D4"},
    "K9018": {"ubicacion": "3D4B2", "contado": 3},
    "K756":  {"ubicacion": "3E1B4", "contado": 20, "revisar": True,
              "nota": "19 uds en 3E1B4 + 1 ud en 3E2B4 · confirmar si son dos sitios"},
}


def clave(ref) -> str:
    """Para COMPARAR: fuera espacios, guiones y mayúsculas."""
    return re.sub(r"[^A-Z0-9]", "", str(ref or "").upper())


def limpia(ref) -> str:
    """Para MOSTRAR: sin espacios (José: «ninguno debe tenerlo, todo es junto»)."""
    return re.sub(r"\s+", "", str(ref or "").strip())


def num(v):
    if v in (None, ""):
        return None
    try:
        return float(str(v).replace(",", "."))
    except ValueError:
        return None


# ── Ubicaciones ────────────────────────────────────────────────────────────
UBI = re.compile(r"^(\d)([A-Z])(\d)([A-Z])(\d+)$")


def orden_ubicacion(u):
    """Clave de orden NATURAL: el hueco 10 va después del 9, no entre el 1 y el 2.
    Las que no siguen el patrón (los altillos) van al final, alfabéticas."""
    m = UBI.match(str(u or "").strip().upper())
    if not m:
        return (1, str(u or "").upper(), 0, "", 0, "", 0)
    return (0, "", int(m.group(1)), m.group(2), int(m.group(3)), m.group(4), int(m.group(5)))


def huecos_por_estanteria(ubicaciones):
    """Huecos libres: si una estantería tiene el 1, el 2 y el 5, faltan el 3 y el 4.
    Solo se miran los que siguen el patrón; los altillos no numeran igual."""
    grupos = defaultdict(set)
    for u in ubicaciones:
        m = UBI.match(str(u or "").strip().upper())
        if m:
            grupos[m.group(1) + m.group(2) + m.group(3) + m.group(4)].add(int(m.group(5)))
    fuera = []
    for g, usados in grupos.items():
        for n in sorted(set(range(1, max(usados) + 1)) - usados):
            fuera.append({"hueco": f"{g}{n}", "estanteria": g,
                          "ocupados": ", ".join(str(x) for x in sorted(usados))})
    fuera.sort(key=lambda x: orden_ubicacion(x["hueco"]))
    return fuera


def cabecera(ws, titulos, fila=1, color=AZUL):
    for i, t in enumerate(titulos, 1):
        c = ws.cell(row=fila, column=i, value=t)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=color)
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[fila].height = 30


def separador(ws, fila, texto, color):
    ws.cell(row=fila, column=1, value=texto)
    for c in range(1, 9):
        cel = ws.cell(row=fila, column=c)
        cel.fill = PatternFill("solid", fgColor=color)
        cel.font = Font(bold=True, color="FFFFFF", size=11)
    ws.row_dimensions[fila].height = 22


def main() -> int:
    if not ORIGEN.exists():
        print(f"No encuentro {ORIGEN}")
        return 1

    ws = load_workbook(ORIGEN, read_only=True, data_only=True)["Comparativa"]
    crudo = [f for f in ws.iter_rows(min_row=2, values_only=True) if f[0] not in (None, "")]

    # ── Fusionar por referencia normalizada ──
    art = {}
    fusionados = []
    for f in crudo:
        k = clave(f[0])
        ref, desc, rev, ubic, sist, cont, dif, est, artsis = f[0], f[1], f[2], f[3], f[4], f[5], f[6], f[7], f[8]
        if k not in art:
            art[k] = {"clave": k, "ref": limpia(ref), "desc": desc or "", "ubicacion": ubic or "",
                      "sistema": num(sist), "contado": num(cont), "revisado": num(rev),
                      "estado_ori": est, "articulo": artsis or "", "en_iberdap": artsis not in (None, ""),
                      "nota": ""}
            continue
        # Segunda aparición: es la fila que José añadió a mano
        a = art[k]
        fusionados.append(a["ref"])
        if num(rev) is not None:
            a["revisado"] = num(rev)
        if ubic and not a["ubicacion"]:
            a["ubicacion"] = ubic                      # la suya aporta la que faltaba
        a["nota"] = "fusionada con la fila que añadiste a mano"

    # ── Decisiones caso a caso ──
    for k, d in DECISIONES.items():
        if k not in art:
            continue
        a = art[k]
        if "ubicacion" in d:
            a["ubicacion"] = d["ubicacion"]
        if "contado" in d:
            a["revisado"] = d["contado"]
        if d.get("nota"):
            a["nota"] = d["nota"]
        a["forzar_revisar"] = d.get("revisar", False)

    # ── Estado final de cada referencia ──
    for a in art.values():
        # La cantidad buena: la revisada si existe, si no la contada
        a["final"] = a["revisado"] if a["revisado"] is not None else a["contado"]
        sis = a["sistema"]
        a["dif"] = None if (a["final"] is None or sis is None) else round(a["final"] - sis, 2)

        if a.get("forzar_revisar"):
            a["estado"] = "REVISAR"
        elif a["revisado"] is not None:
            a["estado"] = "CONFIRMADO"
        elif a["dif"] == 0:
            a["estado"] = "CONFIRMADO"
        elif a["dif"] is None:
            a["estado"] = "SIN CONTAR" if a["final"] is None else "REVISAR"
        else:
            a["estado"] = "DIFERENCIA"

        etiquetas = []
        if not a["en_iberdap"]:
            etiquetas.append("NO ESTABA EN IBERDAP")
        if a["ref"] in fusionados:
            etiquetas.append("FUSIONADA")
        if a["final"] not in (None, 0) and not a["ubicacion"]:
            etiquetas.append("SIN UBICACION")
        a["etiquetas"] = " · ".join(etiquetas)

    # ── Tres bloques, en el orden en que José va a trabajar ──
    todos = list(art.values())
    confirmados = [a for a in todos if a["estado"] == "CONFIRMADO"]
    sin_ubi = [a for a in todos if a["estado"] != "CONFIRMADO" and not a["ubicacion"]]
    difs = [a for a in todos if a["estado"] != "CONFIRMADO" and a["ubicacion"]]

    confirmados.sort(key=lambda a: orden_ubicacion(a["ubicacion"]))
    difs.sort(key=lambda a: orden_ubicacion(a["ubicacion"]))   # POR UBICACION, no por tamaño
    sin_ubi.sort(key=lambda a: a["ref"])

    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Listado corregido"
    COLS = ["Referencia", "Descripcion", "Ubicacion", "Stock sistema",
            "Cantidad final", "Diferencia", "Estado", "Notas"]
    cabecera(ws1, COLS)

    r = 2
    for titulo, bloque, color in (
            (f"CONFIRMADO · {len(confirmados)} referencias · nada que hacer aquí", confirmados, VERDE),
            (f"DIFERENCIAS · {len(difs)} referencias · EN ORDEN DE UBICACIÓN, para recorrer el almacén seguido", difs, AMBAR),
            (f"CON STOCK PERO SIN UBICACIÓN · {len(sin_ubi)} referencias · hay que localizarlas", sin_ubi, ROJO)):
        r += 1
        separador(ws1, r, titulo, color)
        r += 1
        for a in bloque:
            ws1.cell(row=r, column=1, value=a["ref"])
            ws1.cell(row=r, column=2, value=a["desc"])
            ws1.cell(row=r, column=3, value=a["ubicacion"])
            ws1.cell(row=r, column=4, value=a["sistema"])
            ws1.cell(row=r, column=5, value=a["final"])
            ws1.cell(row=r, column=6, value=a["dif"])
            ws1.cell(row=r, column=7, value=a["estado"])
            ws1.cell(row=r, column=8, value=" · ".join(x for x in (a["etiquetas"], a["nota"]) if x))
            if a["estado"] == "CONFIRMADO":
                ws1.cell(row=r, column=7).font = Font(bold=True, color=VERDE)
            elif a["estado"] == "REVISAR":
                ws1.cell(row=r, column=7).font = Font(bold=True, color=ROJO)
            elif a["estado"] == "DIFERENCIA":
                ws1.cell(row=r, column=7).font = Font(bold=True, color=AMBAR)
            if a["dif"] not in (None, 0):
                ws1.cell(row=r, column=6).font = Font(bold=True, color=ROJO if a["dif"] < 0 else AZUL)
            r += 1

    for i, w in enumerate([15, 34, 13, 12, 13, 11, 14, 42], 1):
        ws1.column_dimensions[get_column_letter(i)].width = w
    ws1.freeze_panes = "A2"
    ws1.auto_filter.ref = f"A1:H{r - 1}"

    # ── Hoja 2 · sin ubicación y huecos libres ──
    ws2 = wb.create_sheet("Ubicaciones libres")
    cabecera(ws2, ["SIN UBICACION: referencia", "Descripcion", "Stock", "Contado", "",
                   "HUECO LIBRE", "Estantería", "Puestos ocupados"], color=AZUL_OSC)
    faltan = [a for a in todos if not a["ubicacion"]]
    faltan.sort(key=lambda a: a["ref"])
    huecos = huecos_por_estanteria(a["ubicacion"] for a in todos if a["ubicacion"])
    for i in range(max(len(faltan), len(huecos))):
        f = i + 2
        if i < len(faltan):
            a = faltan[i]
            ws2.cell(row=f, column=1, value=a["ref"])
            ws2.cell(row=f, column=2, value=a["desc"])
            ws2.cell(row=f, column=3, value=a["sistema"])
            ws2.cell(row=f, column=4, value=a["final"])
        if i < len(huecos):
            h = huecos[i]
            ws2.cell(row=f, column=6, value=h["hueco"])
            ws2.cell(row=f, column=7, value=h["estanteria"])
            ws2.cell(row=f, column=8, value=h["ocupados"])
    for i, w in enumerate([16, 32, 9, 10, 3, 14, 12, 26], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w
    ws2.freeze_panes = "A2"
    ws2.auto_filter.ref = f"A1:H{max(len(faltan), len(huecos)) + 1}"

    wb.save(DESTINO)

    print(f"Referencias de partida  : {len(crudo)}")
    print(f"Duplicados fusionados   : {len(fusionados)}  ({', '.join(fusionados)})")
    print(f"Referencias finales     : {len(todos)}")
    print()
    print(f"  CONFIRMADO            : {len(confirmados)}")
    print(f"  DIFERENCIAS           : {len(difs)}   (ordenadas por ubicación)")
    print(f"  SIN UBICACION         : {len(sin_ubi)}")
    print(f"  no estaban en Iberdap : {sum(1 for a in todos if not a['en_iberdap'])}")
    print()
    print(f"  huecos libres detectados: {len(huecos)}")
    print()
    print(f"GUARDADO EN: {DESTINO}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
