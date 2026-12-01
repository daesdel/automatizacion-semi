#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
FASE 9 - GAP SEMI (libro limpio).

Genera GAP_SEMI_Limpio.xlsx con:
  - DATA IN: cabeceras JIRA (fila 1), índice (fila 2), datos desde A3.
  - SEGUIMIENTO: índice (fila 1), cabeceras (fila 2), datos desde A3,
    replicando la estructura de GAP semi.xlsx.
  - GAP FY25_26 (2): 29 columnas de fórmulas clonadas del original para los
    IR de DATA IN con PIR FY27/FY28, Tipo de Incidencia "Despliegue IR" y
    Estado en el conjunto de seguimiento.
"""

import re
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
ORIGINAL = _arg("original", BASE / "GAP semi.xlsx")
OUT = _arg("out", JIRA.parent / "resultados_app" / "GAP_SEMI_Limpio.xlsx")

ESTADOS = {
    "Replanteo solicitado IR", "CANDIDATOS", "Pdte Planos M2",
    "Pdte Aprobación M2", "M2 Towerco", "Pdte Aprobación Acta Replanteo",
    "Acta Towerco",
}
HOJA_GAP = "GAP FY25_26 (2)"


def _leer(path, hoja, fila_cabecera, fila_datos):
    wb = CalamineWorkbook.from_path(str(path))
    filas = wb.get_sheet_by_name(hoja).to_python(skip_empty_area=True)
    hdr = list(filas[fila_cabecera - 1])
    datos = [list(f) for f in filas[fila_datos - 1:]]
    if len(hdr) < 5 or sum(1 for h in hdr if h not in (None, "")) < 5:
        wb0 = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws0 = wb0[hoja]
        hdr = [ws0.cell(row=fila_cabecera, column=c).value
               for c in range(1, (ws0.max_column or 1) + 1)]
        wb0.close()
    return hdr, datos


def _plantilla_formulas():
    wb = openpyxl.load_workbook(ORIGINAL, read_only=True, data_only=False)
    ws = wb[HOJA_GAP]
    hdr = [ws.cell(row=1, column=c).value for c in range(1, 31)]
    formulas = [ws.cell(row=2, column=c).value for c in range(1, 31)]
    wb.close()
    return hdr, formulas


def _desplazar(formula, fila):
    """A2/Q2/X2:AB2 -> Ar/Qr/Xr:ABr, sin tocar constantes."""
    if not isinstance(formula, str) or fila == 2:
        return formula
    return re.sub(r"(\$?[A-Z]{1,2}\$?)2(?![0-9])", rf"\g<1>{fila}", formula)


def _filtrar(hdr, datos):
    idx = {str(h).strip(): i for i, h in enumerate(hdr) if h}
    i_pir, i_tipo, i_est = idx.get("PIR"), idx.get("Tipo de Incidencia"), idx.get("Estado")
    i_clave = idx.get("Clave")
    salida = []
    for fila in datos:
        if i_clave is None or i_clave >= len(fila):
            continue
        pir = str(fila[i_pir] if i_pir is not None and i_pir < len(fila) else "").upper()
        tipo = str(fila[i_tipo] if i_tipo is not None and i_tipo < len(fila) else "").strip()
        estado = str(fila[i_est] if i_est is not None and i_est < len(fila) else "").strip()
        if ("FY27" in pir or "FY28" in pir) and tipo == "Despliegue IR" and estado in ESTADOS:
            salida.append(str(fila[i_clave]).strip())
    return salida


def _fmt(wb):
    return (wb.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1,
                           "align": "center", "valign": "vcenter",
                           "text_wrap": True}),
            wb.add_format({"border": 1, "align": "center"}),
            wb.add_format({"num_format": "dd/mm/yyyy"}))


def _escribir_tabla(ws, cabeceras, datos, f_cab, f_fecha, fila_datos=3,
                    indice=True):
    if indice:
        ws.write_row(0, 0, [None] + list(range(1, len(cabeceras))), f_cab)
        hs = [str(h) if h is not None else "" for h in cabeceras]
        if hs and hs[0].strip().lower() in ("unnamed: 0", "none"):
            hs[0] = ""
        ws.write_row(1, 0, hs, f_cab)
    else:
        ws.write_row(0, 0, [str(h) if h is not None else "" for h in cabeceras], f_cab)
        ws.write_row(1, 0, list(range(1, len(cabeceras) + 1)), f_cab)
    for i, fila in enumerate(datos, start=fila_datos - 1):
        for j in range(len(cabeceras)):
            v = fila[j] if j < len(fila) else None
            if isinstance(v, (datetime, date)):
                ws.write_datetime(i, j, v, f_fecha)
            else:
                ws.write(i, j, v)


def construir(hdr_j, datos_j, hdr_s, datos_s, hdr_gap, formulas_gap, irs_gap):
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb = xlsxwriter.Workbook(str(OUT), {"constant_memory": True,
                                        "strings_to_numbers": False})
    f_cab, f_num, f_fecha = _fmt(wb)

    wd = wb.add_worksheet("DATA IN")
    _escribir_tabla(wd, hdr_j, datos_j, f_cab, f_fecha, fila_datos=3, indice=False)
    wd.freeze_panes(2, 1)

    ws = wb.add_worksheet("SEGUIMIENTO")
    _escribir_tabla(ws, hdr_s, datos_s, f_cab, f_fecha, fila_datos=3, indice=True)
    ws.freeze_panes(2, 1)

    wg = wb.add_worksheet(HOJA_GAP)
    wg.write_row(0, 0, [str(h) if h is not None else "" for h in hdr_gap], f_cab)
    for r, ir in enumerate(irs_gap, start=2):
        wg.write_string(r - 1, 0, ir)
        for c, formula in enumerate(formulas_gap[1:], start=1):
            wg.write_formula(r - 1, c, _desplazar(formula, r))
    wg.freeze_panes(1, 1)
    wb.close()
    return OUT


def main():
    print("=" * 70)
    print("  FASE 9 · GAP SEMI (libro limpio)")
    print("=" * 70)
    for p in (JIRA, SEGUIMIENTO, ORIGINAL):
        if not p.is_file():
            sys.exit(f"No existe {p}")

    hdr_j, datos_j = _leer(JIRA, "IR_VDF", 4, 5)
    hdr_s, datos_s = _leer(SEGUIMIENTO, "NUEVO SEGUIMIENTO", 1, 3)
    hdr_gap, formulas_gap = _plantilla_formulas()
    irs_gap = _filtrar(hdr_j, datos_j)

    print(f"  JIRA: {len(datos_j):,} filas | {len(hdr_j)} columnas")
    print(f"  SEGUIMIENTO: {len(datos_s):,} filas | {len(hdr_s)} columnas")
    print(f"  GAP: {len(irs_gap):,} IR (FY27/FY28, Despliegue IR y estado válido)")

    if "--dry-run" in sys.argv:
        print("  [DRY-RUN] No se escribe ningún archivo.")
        return

    construir(hdr_j, datos_j, hdr_s, datos_s, hdr_gap, formulas_gap, irs_gap)
    print(f"  [OK] {OUT} ({OUT.stat().st_size / 1e6:.1f} MB)")
    print("       Hojas: DATA IN · SEGUIMIENTO · GAP FY25_26 (2)")


if __name__ == "__main__":
    main()
