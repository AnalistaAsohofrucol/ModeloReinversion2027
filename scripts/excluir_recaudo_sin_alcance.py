# -*- coding: utf-8 -*-
r"""Paso GV (Corrida 12): saca del recaudo 2027 a los departamentos sin recaudo propio.

Guaviare no tiene recaudo por domicilio (hoja oficial 'Proyeccion_Recaudo' = $0).
Los $8,7 M que tenía en la hoja 'Proyeccion_Recaudo_GS_C' venían solo de la
corrección de grandes superficies (variante C): su participación en el
abastecimiento SIPSA del mercado de Bogotá. Desde la Corrida 12 sale del modelo
(EXCLUDED_SIN_RECAUDO en src/config.py), y esa parte del recaudo con origen
Bogotá se reparte entre los demás departamentos de origen con las mismas
participaciones SIPSA, renormalizadas sin Guaviare, por línea (hortalizas, frutas
y otros). El total nacional no cambia.

Entrada : data/Data_Parametros_2027.xlsx, hoja 'Proyeccion_Recaudo_GS_C' (no se modifica)
          data/results/analisis_gs/gs_sipsa_bogota_shares.csv (participaciones SIPSA)
Salida  : hoja nueva 'Proyeccion_Recaudo_GS_C12' en el mismo libro (respaldo previo
          en data/backups) y results/recaudo_sin_guaviare_2027.xlsx (trazabilidad).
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

HOJA_BASE = "Proyeccion_Recaudo_GS_C"
# Desde la Corrida 13 la hoja del modelo (RECAUDO_2027_SHEET) es la GS_C13, que arma el paso CEA
# a partir de esta. El paso GV siempre escribe la GS_C12.
RECAUDO_2027_SHEET = "Proyeccion_Recaudo_GS_C12"
SHARES = ROOT / "data/results/analisis_gs/gs_sipsa_bogota_shares.csv"
# Recaudo con origen Bogotá 2027 por línea (Fase 3a, igual que aplicar_correccion_gs_ml_c.py)
BOLSAS = {"FRUTA + PLATANO": 1_702_442_288.96, "VERDURAS Y HORTALIZAS": 1_060_254_122.09,
          "AGREGADO (F+H)": 73_421_101.01}


def main() -> int:
    if RECAUDO_2027_SHEET == HOJA_BASE:
        print("RECAUDO_2027_SHEET apunta a la hoja base: no hay departamentos por excluir.")
        return 0
    base = pd.read_excel(DATA_PARAMETROS_2027_PATH, sheet_name=HOJA_BASE)
    base = base[base["Departamento"].notna() & (base["Departamento"].astype(str).str.upper() != "TOTAL")].copy()
    base["Valor"] = pd.to_numeric(base["Valor"])
    sh = pd.read_csv(SHARES)
    sh = sh[sh["Departamento"] != "TOTAL"]

    aporte = pd.Series(0.0, index=base["Departamento"])
    detalle = []
    for grupo, bolsa in BOLSAS.items():
        g = sh[sh["Grupo"] == grupo].set_index("Departamento")["share"]
        sale = g[g.index.isin(EXCLUDED_SIN_RECAUDO)].sum()
        quedan = g[~g.index.isin(EXCLUDED_SIN_RECAUDO)]
        monto = bolsa * sale
        reparto = monto * quedan / quedan.sum()
        faltan = set(reparto.index) - set(aporte.index)
        if faltan:
            raise ValueError(f"Departamentos SIPSA sin fila en {HOJA_BASE}: {sorted(faltan)}")
        aporte = aporte.add(reparto, fill_value=0.0)
        detalle.append((grupo, bolsa, sale, monto))
        print(f"  {grupo:22s} participación excluida {sale:.6f} -> ${monto:,.2f} repartidos")

    sale_total = float(base.loc[base["Departamento"].isin(EXCLUDED_SIN_RECAUDO), "Valor"].sum())
    reparto_total = float(aporte.sum())
    if abs(sale_total - reparto_total) > 1.0:
        raise ValueError(f"El recaudo excluido ({sale_total:,.2f}) no coincide con lo repartido "
                         f"({reparto_total:,.2f}): revisar participaciones SIPSA.")
    nuevo = base.set_index("Departamento")["Valor"].add(aporte, fill_value=0.0)
    nuevo[nuevo.index.isin(EXCLUDED_SIN_RECAUDO)] = 0.0
    if abs(float(nuevo.sum()) - RECAUDO_2027_TOTAL) > 1.0:
        raise ValueError(f"La hoja nueva suma {nuevo.sum():,.2f}, no {RECAUDO_2027_TOTAL:,}")

    respaldo = ROOT / "data/backups" / f"Data_Parametros_2027_antes_GV_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    respaldo.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(DATA_PARAMETROS_2027_PATH, respaldo)
    wb = openpyxl.load_workbook(DATA_PARAMETROS_2027_PATH)
    if RECAUDO_2027_SHEET in wb.sheetnames:
        del wb[RECAUDO_2027_SHEET]
    ws = wb.create_sheet(RECAUDO_2027_SHEET)
    ws.append(["Departamento", "Valor"])
    for d in base["Departamento"]:
        ws.append([d, float(nuevo[d])])
    ws.append(["Total", float(nuevo.sum())])
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 20
    for fila in ws.iter_rows(min_row=2, min_col=2, max_col=2):
        fila[0].number_format = "#,##0"
    wb.save(DATA_PARAMETROS_2027_PATH)

    traza = pd.DataFrame({"Departamento": base["Departamento"].values,
                          "Recaudo GS_C (Corrida 11)": base["Valor"].values})
    traza["Ajuste por exclusión"] = traza["Departamento"].map(lambda d: float(nuevo[d]) - float(base.set_index("Departamento").loc[d, "Valor"]))
    traza[f"Recaudo {RECAUDO_2027_SHEET}"] = traza["Departamento"].map(lambda d: float(nuevo[d]))
    traza.loc[len(traza)] = ["TOTAL", traza.iloc[:, 1].sum(), traza.iloc[:, 2].sum(), traza.iloc[:, 3].sum()]
    salida = ROOT / "results/recaudo_sin_guaviare_2027.xlsx"
    with pd.ExcelWriter(salida) as xw:
        traza.to_excel(xw, sheet_name="Recaudo", index=False)
        pd.DataFrame(detalle, columns=["Línea SIPSA", "Recaudo origen Bogotá", "Participación excluida",
                                       "Monto repartido"]).to_excel(xw, sheet_name="Por línea", index=False)
    print(f"Excluidos: {', '.join(EXCLUDED_SIN_RECAUDO)} (${sale_total:,.2f} repartidos)")
    print(f"Hoja {RECAUDO_2027_SHEET} escrita en {DATA_PARAMETROS_2027_PATH.name}; respaldo {respaldo.name}")
    print(f"Trazabilidad: {salida.relative_to(ROOT)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
