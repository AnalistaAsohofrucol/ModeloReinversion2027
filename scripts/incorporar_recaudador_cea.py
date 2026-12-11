# -*- coding: utf-8 -*-
r"""Paso CEA (Corrida 13): suma un nuevo recaudador de grandes superficies, CEA.

CEA tiene sede fiscal en Atlántico y solo recauda mango (línea de frutas). Su recaudo
proyectado 2027 ($293.947.653) ya está dentro de la proyección por domicilio de Atlántico.
Como reporta el origen discriminado por departamento, se le aplica la misma corrección que a
las otras ocho cadenas:

  1. se retira el valor completo de la sede (Atlántico);
  2. se suma a cada departamento de origen lo que reporta CEA;
  3. Urabá se suma a Antioquia;
  4. lo que CEA reporta con origen Bogotá se reparte con las participaciones SIPSA de
     frutas, sin Bogotá y sin los departamentos excluidos (Guaviare), igual que el resto
     del recaudo con origen Bogotá (paso GS3 y paso GV).

La operación es de suma cero: el total nacional no cambia.

Entrada : data/Data_Parametros_2027.xlsx, hoja 'Proyeccion_Recaudo_GS_C12' (salida del paso GV)
          data/Recaudo_GS_CEA_2027.xlsx (origen de CEA)
          data/results/analisis_gs/gs_sipsa_bogota_shares.csv
Salida  : hoja 'Proyeccion_Recaudo_GS_C13' (RECAUDO_2027_SHEET) y results/recaudo_gs_cea_2027.xlsx
"""
import shutil
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from src.config import (  # noqa: E402
    DATA_PARAMETROS_2027_PATH, EXCLUDED_SIN_RECAUDO, RECAUDO_2027_SHEET, RECAUDO_2027_TOTAL,
)

HOJA_BASE = "Proyeccion_Recaudo_GS_C12"
ENTRADA = ROOT / "data" / "Recaudo_GS_CEA_2027.xlsx"
SHARES = ROOT / "data/results/analisis_gs/gs_sipsa_bogota_shares.csv"
SALIDA = ROOT / "results" / "recaudo_gs_cea_2027.xlsx"
SEDE = "ATLANTICO"
DOMICILIO_CEA = 293_947_653
GRUPO_SIPSA = "FRUTA + PLATANO"          # CEA solo recauda mango
NOMBRES = {"GUAJIRA": "LA GUAJIRA", "VALLE": "VALLE DEL CAUCA", "URABA": "ANTIOQUIA",
           "NARINO": "NARIÑO", "NORTE SANTANDER": "NORTE DE SANTANDER"}


def leer_origen() -> pd.Series:
    o = pd.read_excel(ENTRADA, sheet_name="Origen_CEA_2027")
    o = o[o.iloc[:, 0].notna() & (o.iloc[:, 0].astype(str).str.upper() != "TOTAL")]
    o.columns = ["Departamento", "Valor"]
    o["Departamento"] = o["Departamento"].astype(str).str.strip().str.upper().replace(NOMBRES)
    return o.groupby("Departamento")["Valor"].sum().astype(float)


def main() -> int:
    if RECAUDO_2027_SHEET == HOJA_BASE:
        print("RECAUDO_2027_SHEET apunta a la hoja de la Corrida 12: CEA no se incorpora.")
        return 0
    base = pd.read_excel(DATA_PARAMETROS_2027_PATH, sheet_name=HOJA_BASE)
    base = base[base["Departamento"].notna() & (base["Departamento"].astype(str).str.upper() != "TOTAL")].copy()
    base["Valor"] = pd.to_numeric(base["Valor"])
    base = base.set_index("Departamento")["Valor"]

    origen = leer_origen()
    if abs(origen.sum() - DOMICILIO_CEA) > 1.0:
        raise ValueError(f"El origen de CEA suma {origen.sum():,.0f}, no {DOMICILIO_CEA:,}")
    bogota = float(origen.pop("BOGOTA")) if "BOGOTA" in origen.index else 0.0

    sh = pd.read_csv(SHARES)
    sh = sh[(sh["Departamento"] != "TOTAL") & (sh["Grupo"] == GRUPO_SIPSA)
            & ~sh["Departamento"].isin(EXCLUDED_SIN_RECAUDO)].set_index("Departamento")["share"]
    reparto_bogota = bogota * sh / sh.sum()

    faltan = (set(origen.index) | set(reparto_bogota.index)) - set(base.index)
    if faltan:
        raise ValueError(f"Departamentos sin fila en {HOJA_BASE}: {sorted(faltan)}")

    traza = pd.DataFrame(index=base.index)
    traza["Recaudo GS_C12 (Corrida 12)"] = base
    traza["Remoción sede CEA"] = 0.0
    traza.loc[SEDE, "Remoción sede CEA"] = -float(DOMICILIO_CEA)
    traza["CEA al origen (reportado)"] = origen.reindex(traza.index).fillna(0.0)
    traza["CEA origen Bogotá (SIPSA frutas)"] = reparto_bogota.reindex(traza.index).fillna(0.0)
    traza["Ajuste CEA"] = traza.iloc[:, 1:4].sum(axis=1)
    traza[f"Recaudo {RECAUDO_2027_SHEET}"] = traza.iloc[:, 0] + traza["Ajuste CEA"]
    nuevo = traza[f"Recaudo {RECAUDO_2027_SHEET}"]
    if abs(float(traza["Ajuste CEA"].sum())) > 1.0:
        raise ValueError("La corrección de CEA no es de suma cero.")
    if abs(float(nuevo.sum()) - RECAUDO_2027_TOTAL) > 1.0:
        raise ValueError(f"La hoja nueva suma {nuevo.sum():,.2f}, no {RECAUDO_2027_TOTAL:,}")
    for d in EXCLUDED_SIN_RECAUDO:
        if abs(float(nuevo.get(d, 0.0))) > 1e-6:
            raise ValueError(f"{d} quedó con recaudo después de la corrección de CEA")

    respaldo = ROOT / "data/backups" / f"Data_Parametros_2027_antes_CEA_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    respaldo.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(DATA_PARAMETROS_2027_PATH, respaldo)
    wb = openpyxl.load_workbook(DATA_PARAMETROS_2027_PATH)
    if RECAUDO_2027_SHEET in wb.sheetnames:
        del wb[RECAUDO_2027_SHEET]
    ws = wb.create_sheet(RECAUDO_2027_SHEET)
    ws.append(["Departamento", "Valor"])
    for d in base.index:
        ws.append([d, float(nuevo[d])])
    ws.append(["Total", float(nuevo.sum())])
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 20
    for fila in ws.iter_rows(min_row=2, min_col=2, max_col=2):
        fila[0].number_format = "#,##0"
    wb.save(DATA_PARAMETROS_2027_PATH)

    traza = traza.reset_index()
    traza.loc[len(traza)] = ["TOTAL"] + [traza[c].sum() for c in traza.columns[1:]]
    resumen = pd.DataFrame([
        ["Recaudador", "CEA"], ["Sede fiscal", SEDE], ["Línea", "Frutas (mango)"],
        ["Recaudo domicilio 2027", DOMICILIO_CEA], ["Origen reportado fuera de Bogotá", float(origen.sum())],
        ["Origen Bogotá repartido por SIPSA (frutas)", bogota],
    ], columns=["Concepto", "Valor"])
    with pd.ExcelWriter(SALIDA) as xw:
        traza.to_excel(xw, sheet_name="Recaudo", index=False)
        resumen.to_excel(xw, sheet_name="Resumen", index=False)
        reparto_bogota.rename("Monto").to_frame().to_excel(xw, sheet_name="Bogotá por SIPSA")
    print(f"CEA: ${DOMICILIO_CEA:,} sale de {SEDE}; ${origen.sum():,.0f} al origen reportado y "
          f"${bogota:,.0f} de Bogotá por SIPSA (frutas).")
    print(f"Atlántico neto: {traza.set_index('Departamento').loc[SEDE, 'Ajuste CEA']:,.0f}")
    print(f"Hoja {RECAUDO_2027_SHEET} escrita en {DATA_PARAMETROS_2027_PATH.name}; respaldo {respaldo.name}")
    print(f"Trazabilidad: {SALIDA.relative_to(ROOT)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
