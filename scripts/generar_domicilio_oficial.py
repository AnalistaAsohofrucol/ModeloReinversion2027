#!/usr/bin/env python
r"""
Genera la proyección de recaudo por domicilio 2027 del lado ML a partir de la
base OFICIAL del piso legal (Data_Parametros_2027.xlsx, hoja RECAUDO_2027_SHEET,
hoy 'Proyeccion_Recaudo_GS_C'), para que cuadre con la meta de recaudo 2027
($62.078.637.796).

Contexto (Corrida 6, 2026-11-10): el archivo anterior
'Proyeccion_recaudo_domicilio_GS_C_2027.xlsx' sumaba $65.822.311.680 (otra
proyección, 1-6 % más alta por departamento y sin CHOCO ni GUAVIARE) y además
sus filas no cuadraban con su propia fila TOTAL. Con este archivo el
domicilio del índice (fomento/fuga, Presupuesto_Legal) y el piso legal usan la
MISMA fuente. El archivo anterior se conserva intacto para trazabilidad.

Salida: data/Proyeccion_recaudo_domicilio_GS_C_2027_oficial.xlsx
        (mismo formato de dos columnas que lee src/data_loader.py).

Uso:
    python scripts/generar_domicilio_oficial.py
"""
import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from src.config import (  # noqa: E402
    DATA_PARAMETROS_2027_PATH, PROYECCION_DOMICILIO_PATH, RECAUDO_2027_SHEET, RECAUDO_2027_TOTAL,
)

COL_DEP = "DEPARTAMENTO/SUBREGIÓN DOMICILIO RECAUDADOR"
COL_VAL = "TOTAL RECAUDO PROYECTADO VIGENCIA 2027"


def main() -> int:
    hoja = pd.read_excel(DATA_PARAMETROS_2027_PATH, sheet_name=RECAUDO_2027_SHEET)
    dep, val = hoja.columns[0], hoja.columns[1]
    hoja = hoja[[dep, val]].dropna(subset=[dep])
    hoja = hoja[~hoja[dep].astype(str).str.upper().str.contains("TOTAL")].copy()
    hoja[val] = pd.to_numeric(hoja[val], errors="coerce").fillna(0.0)

    total = float(hoja[val].sum())
    if abs(total - RECAUDO_2027_TOTAL) > 1.0:
        raise ValueError(f"La hoja {RECAUDO_2027_SHEET} suma {total:,.2f}, no {RECAUDO_2027_TOTAL:,}")

    salida = pd.DataFrame({COL_DEP: hoja[dep].astype(str).str.strip(), COL_VAL: hoja[val]})
    salida = pd.concat([salida, pd.DataFrame({COL_DEP: ["TOTAL"], COL_VAL: [total]})], ignore_index=True)
    PROYECCION_DOMICILIO_PATH.parent.mkdir(parents=True, exist_ok=True)
    salida.to_excel(PROYECCION_DOMICILIO_PATH, index=False)

    print(f"Fuente : {DATA_PARAMETROS_2027_PATH.name} / hoja {RECAUDO_2027_SHEET}")
    print(f"Salida : {PROYECCION_DOMICILIO_PATH.relative_to(ROOT)}")
    print(f"Filas  : {len(salida) - 1} departamentos/subregiones + TOTAL")
    print(f"Total  : ${total:,.2f} (meta oficial ${RECAUDO_2027_TOTAL:,})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
