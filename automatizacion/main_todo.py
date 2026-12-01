#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Ejecuta Pipeline + Fases 6, 7, 8 y 9 en secuencia."""

import subprocess
import sys
from datetime import date
from pathlib import Path

HERE = Path(__file__).resolve().parent


def _arg(nombre, defecto):
    pref = f"--{nombre}="
    for a in sys.argv[1:]:
        if a.startswith(pref):
            return Path(a.split("=", 1)[1]).expanduser()
    return defecto


DATOS = _arg("datos", HERE.parent / "Nueva carpeta (2)")
OUT = _arg("out", DATOS / "resultados_app")
ANTERIOR = _arg("anterior", OUT / "Seguimiento_Previsiones_Limpio.xlsx")
PYTHON = sys.executable


def run(cmd, titulo):
    print("\n" + "=" * 70)
    print("  " + titulo)
    print("=" * 70, flush=True)
    p = subprocess.run([str(x) for x in cmd], cwd=str(HERE.parent))
    if p.returncode != 0:
        sys.exit(f"Fallo en {titulo} (código {p.returncode})")


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    run([PYTHON, HERE / "main.py", f"--datos={DATOS}", f"--out={OUT}",
         f"--anterior={ANTERIOR}"], "Pipeline (Fases 1, 2 y 5)")

    jira = OUT / "JIRA.xlsx"
    prev = OUT / "Seguimiento_Previsiones_Limpio.xlsx"
    seg = OUT / "seguimiento.xlsx"
    hoja = DATOS / "Hoja de cálculo sin título.xlsx"

    run([PYTHON, HERE / "fase6_auditoria.py", f"--jira={jira}",
         f"--hoja={hoja}", f"--seguimiento={seg}", f"--prev={prev}",
         f"--out={OUT / 'Auditoria_Tickets_Faltantes.xlsx'}"], "Fase 6 · Auditoría")

    run([PYTHON, HERE / "fase7_fichero.py", f"--prev={prev}",
         f"--rfoa={DATOS / 'Previsiones de RFOA_central.xlsx'}",
         f"--out={OUT / f'{date.today():%d%m%Y}_FICHERO.xlsx'}"], "Fase 7 · FICHERO")

    run([PYTHON, HERE / "fase8_adicionales.py", f"--jira={jira}",
         f"--adicionales={DATOS / 'ADICIONALES SEGUIMIENTO.xlsx'}",
         f"--backup={DATOS / 'ADICIONALES SEGUIMIENTO_WN-1.xlsx'}",
         f"--out={OUT / 'ADICIONALES_SEMI_Limpio.xlsx'}"], "Fase 8 · Adicionales")

    run([PYTHON, HERE / "fase9_gapsemi.py", f"--jira={jira}",
         f"--seguimiento={seg}",
         f"--original={DATOS / 'GAP semi.xlsx'}",
         f"--out={OUT / 'GAP_SEMI_Limpio.xlsx'}"], "Fase 9 · GAP SEMI")


if __name__ == "__main__":
    main()
