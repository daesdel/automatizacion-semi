#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FASE 9 - GAP SEMI (libro limpio).

Genera resultados_app/GAP_SEMI_Limpio.xlsx con:
  - DATA IN: cabeceras de JIRA IR_VDF (fila 1), índice (fila 2) y datos
    normalizados desde A5.
  - SEGUIMIENTO: cabeceras de NUEVO SEGUIMIENTO (fila 1), índice (fila 2)
    y datos normalizados desde A5.

Multiplataforma: xlsxwriter, sin Excel COM ni macros.
"""

import sys
import warnings
from datetime import date, datetime
from pathlib import Path

import openpyxl
import xlsxwriter
from python_calamine import CalamineWorkbook

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

HERE = Path(__file__).resolve().parent
BASE = HERE.parent / "Nueva carpeta (2)"


def _arg(nombre, defecto):
    pref = f"--{nombre}="
    for a in sys.argv[1:]:
        if a.startswith(pref):
            return Path(a.split("=", 1)[1]).expanduser()
    return defecto


JIRA = _arg("jira", BASE / "resultados_app" / "JIRA.xlsx")
SEGUIMIENTO = _arg("seguimiento", BASE / "resultados_app" / "seguimiento.xlsx")
OUT = _arg("out", BASE / "resultados_app" / "GAP_SEMI_Limpio.xlsx")


def _leer(path, hoja, fila_cabecera, fila_datos):
    wb = CalamineWorkbook.from_path(str(path))
    filas = wb.get_sheet_by_name(hoja).to_python(skip_empty_area=True)
    hdr = list(filas[fila_cabecera - 1])
    datos = [list(f) for f in filas[fila_datos - 1:]]
    # Fallback: si calamine devuelve solo la columna A, leer cabeceras con openpyxl.
    if len(hdr) < 5 or sum(1 for h in hdr if h not in (None, "")) < 5:
        wb0 = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws0 = wb0[hoja]
        hdr = [ws0.cell(row=fila_cabecera, column=c).value
               for c in range(1, (ws0.max_column or 1) + 1)]
        wb0.close()
    return hdr, datos


def _escribir(ws, hdr, datos, f_cab, f_num, f_fecha):
    ncols = max(len(hdr), max((len(f) for f in datos), default=0))
    hdr = list(hdr) + [None] * (ncols - len(hdr))
    ws.write_row(0, 0, [str(h) if h is not None else "" for h in hdr], f_cab)
    ws.write_row(1, 0, list(range(1, ncols + 1)), f_num)
    # Filas 3 y 4 reservadas; datos desde A5.
    for i, fila in enumerate(datos, start=4):
        for j in range(ncols):
            v = fila[j] if j < len(fila) else None
            if isinstance(v, (datetime, date)):
                ws.write_datetime(i, j, v, f_fecha)
            else:
                ws.write(i, j, v)


def construir(hdr_j, datos_j, hdr_s, datos_s):
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(str(OUT), {"constant_memory": True,
                                        "strings_to_numbers": False})
    f_cab = wb.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1,
                           "align": "center", "valign": "vcenter",
                           "text_wrap": True})
    f_num = wb.add_format({"border": 1, "align": "center"})
    f_fecha = wb.add_format({"num_format": "dd/mm/yyyy"})

    _escribir(wb.add_worksheet("DATA IN"), hdr_j, datos_j, f_cab, f_num, f_fecha)
    _escribir(wb.add_worksheet("SEGUIMIENTO"), hdr_s, datos_s,
              f_cab, f_num, f_fecha)
    wb.close()
    return OUT


def main():
    print("=" * 70)
    print("  FASE 9 · GAP SEMI (libro limpio)")
    print("=" * 70)
    for p in (JIRA, SEGUIMIENTO):
        if not p.is_file():
            sys.exit(f"No existe {p}")

    hdr_j, datos_j = _leer(JIRA, "IR_VDF", 4, 5)
    hdr_s, datos_s = _leer(SEGUIMIENTO, "NUEVO SEGUIMIENTO", 1, 3)
    print(f"  JIRA: {len(datos_j):,} filas | {len(hdr_j)} columnas")
    print(f"  SEGUIMIENTO: {len(datos_s):,} filas | {len(hdr_s)} columnas")

    if "--dry-run" in sys.argv:
        print("  [DRY-RUN] No se escribe ningún archivo.")
        return

    construir(hdr_j, datos_j, hdr_s, datos_s)
    print(f"  [OK] {OUT} ({OUT.stat().st_size / 1e6:.1f} MB)")
    print("       Hojas: DATA IN · SEGUIMIENTO")


if __name__ == "__main__":
    main()
