#!/usr/bin/env python
r"""
Tabla de inversión departamental 2027 (formato de presentación).

Presenta la asignación final del modelo (data/results/05_asignacion_final.csv)
en el formato de la tabla de proyección de inversión usada con la Junta:

  Valor neto disponible  = participación del departamento en la bolsa neta
                           (recaudo 2027 × bolsa neta / recaudo total)
  Meta mínima (50 %)     = piso legal (Ley 118/1994, Art. 8)  [Piso_Legal_50]
  Asignación por modelo  = remanente del Plan Nacional repartido con el share
                           que estiman los modelos (Ridge + Random Forest)
                           [PNFH_Equidad]
  Compromisos formulados = Fitosanitario + Proyectos que ya superan la meta
  sobre la meta            mínima del departamento [max(0, Fito+Proy-Piso)]
  Proyección de inversión = Meta mínima + Asignación por modelo + Compromisos
                           sobre la meta  (= Total_Recibido)

  Ejecución de la proyección:
    Ya formulado  = Fitosanitario + Proyectos
    Por formular  = Plan Nacional (PNFH = Proyección - Ya formulado)

Identidad verificada por departamento:
    Proyección = Meta mínima + Asignación por modelo + Compromisos sobre la meta
               = Fitosanitario + Proyectos + Plan Nacional

Salida: results/tabla_inversion_departamental_2027.xlsx
Uso:    python scripts/generar_tabla_inversion_departamental.py
"""
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from src.config import BOLSA_2027, PARAM_FUNC_PATH  # noqa: E402

ENTRADA = ROOT / "data" / "results" / "05_asignacion_final.csv"
SALIDA = ROOT / "results" / "tabla_inversion_departamental_2027.xlsx"

REGION = {
    "ATLANTICO": "CARIBE", "BOLIVAR": "CARIBE", "CORDOBA": "CARIBE", "CESAR": "CARIBE",
    "LA GUAJIRA": "CARIBE", "MAGDALENA": "CARIBE", "SUCRE": "CARIBE",
    "VALLE DEL CAUCA": "PACIFICA", "CHOCO": "PACIFICA", "NARIÑO": "PACIFICA", "CAUCA": "PACIFICA",
    "ANTIOQUIA": "EJE CAFETERO Y ANTIOQUIA", "QUINDIO": "EJE CAFETERO Y ANTIOQUIA",
    "CALDAS": "EJE CAFETERO Y ANTIOQUIA", "RISARALDA": "EJE CAFETERO Y ANTIOQUIA",
    "PUTUMAYO": "AMAZONIA", "CAQUETA": "AMAZONIA",
    "GUAVIARE": "LLANOS / ORINOQUIA", "META": "LLANOS / ORINOQUIA",
    "CASANARE": "LLANOS / ORINOQUIA", "ARAUCA": "LLANOS / ORINOQUIA",
    "BOYACA": "CENTRAL", "NORTE DE SANTANDER": "CENTRAL", "TOLIMA": "CENTRAL", "HUILA": "CENTRAL",
    "CUNDINAMARCA": "CENTRAL", "SANTANDER": "CENTRAL",
}
ORDEN_REGION = ["CARIBE", "PACIFICA", "EJE CAFETERO Y ANTIOQUIA", "CENTRAL", "LLANOS / ORINOQUIA", "AMAZONIA"]


def construir() -> pd.DataFrame:
    d = pd.read_csv(ENTRADA)
    ya_formulado = d["Fitosanitario"] + d["Proyectos"]
    t = pd.DataFrame({
        "Departamento": d["Departamento"],
        "Región": d["Departamento"].map(REGION).fillna("SIN REGIÓN"),
        "Valor neto disponible 2027": 2 * d["Piso_Legal_50"],
        "Meta mínima de inversión (50 %)": d["Piso_Legal_50"],
        "Asignación adicional": d["Total_Recibido"] - d["Piso_Legal_50"],
        "Asignación por modelo": d["PNFH_Equidad"] + d["PNFH_Fomento"],
        "Programas sectoriales sobre la meta": np.maximum(ya_formulado - d["Piso_Legal_50"], 0.0),
        "Proyección de inversión 2027": d["Total_Recibido"],
        "Ya formulado: Fitosanitario": d["Fitosanitario"],
        "Ya formulado: Proyectos": d["Proyectos"],
        "Por formular: Plan Nacional": d["Total_Recibido"] - ya_formulado,
    })
    dif = (t["Asignación por modelo"] + t["Programas sectoriales sobre la meta"] - t["Asignación adicional"]).abs().max()
    if dif > 1.0:
        raise ValueError(f"Asignación adicional ≠ Modelo + Programas sectoriales (máx. dif {dif:,.2f})")
    if abs(t["Proyección de inversión 2027"].sum() - BOLSA_2027) > 1.0:
        raise ValueError("La proyección total no suma la bolsa neta")
    t["_o"] = t["Región"].map({r: i for i, r in enumerate(ORDEN_REGION)})
    t = t.sort_values(["_o", "Proyección de inversión 2027"], ascending=[True, False]).drop(columns="_o")
    total = {"Departamento": "Total", "Región": ""}
    total.update({c: t[c].sum() for c in t.columns[2:]})
    return pd.concat([t, pd.DataFrame([total])], ignore_index=True)


PRINCIPAL = ["Departamento", "Región", "Valor neto disponible 2027", "Meta mínima de inversión (50 %)",
             "Asignación adicional", "Proyección de inversión 2027", "Ya formulado: Fitosanitario",
             "Ya formulado: Proyectos", "Por formular: Plan Nacional"]
DETALLE = ["Departamento", "Región", "Meta mínima de inversión (50 %)", "Asignación adicional",
           "Asignación por modelo", "Programas sectoriales sobre la meta", "Proyección de inversión 2027"]


def _formatear(ws, n_cols: int) -> None:
    verde = PatternFill("solid", fgColor="1E6B34")
    gris = PatternFill("solid", fgColor="EAF2EC")
    linea = Side(style="thin", color="1E6B34")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = verde
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 48
    for fila in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for c in fila[2:]:
            c.number_format = '"$" #,##0'
        for c in fila:
            c.border = Border(bottom=linea)
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
        c.fill = gris
        c.border = Border(top=Side(style="double", color="1E6B34"))
    for j, a in enumerate([22, 26] + [19] * (n_cols - 2), 1):
        ws.column_dimensions[get_column_letter(j)].width = a
    ws.freeze_panes = "C2"


def escribir(t: pd.DataFrame) -> None:
    from src.excel_seguro import guardar_seguro
    SALIDA.parent.mkdir(parents=True, exist_ok=True)
    guardar_seguro(SALIDA, lambda ruta: _escribir_en(t, ruta))


def _escribir_en(t: pd.DataFrame, ruta: Path) -> None:
    verde = PatternFill("solid", fgColor="1E6B34")
    with pd.ExcelWriter(ruta, engine="openpyxl") as w:
        t[PRINCIPAL].to_excel(w, sheet_name="Inversión departamental", index=False)
        _formatear(w.sheets["Inversión departamental"], len(PRINCIPAL))
        t[DETALLE].to_excel(w, sheet_name="Detalle técnico", index=False)
        _formatear(w.sheets["Detalle técnico"], len(DETALLE))

        tot = t.iloc[-1]
        notas = pd.DataFrame({
            "Concepto": [
                "Bolsa neta de inversión 2027",
                "Meta mínima de inversión (50 %)",
                "Asignación adicional",
                "Proyección de inversión 2027",
                "   Ya formulado (Fitosanitario + Proyectos)",
                "   Por formular (Plan Nacional)",
            ],
            "Valor": [
                BOLSA_2027, tot["Meta mínima de inversión (50 %)"], tot["Asignación adicional"],
                tot["Proyección de inversión 2027"],
                tot["Ya formulado: Fitosanitario"] + tot["Ya formulado: Proyectos"],
                tot["Por formular: Plan Nacional"],
            ],
            "Cómo se calcula": [
                f"Parámetros de funcionamiento ({PARAM_FUNC_PATH.name}, Param_Func: A+B+C-D-E)",
                "50 % del valor neto disponible de cada departamento (Ley 118 de 1994, art. 8)",
                "Inversión por encima de la meta mínima, asignada con los modelos de equidad (Ridge y Random Forest, "
                "entrenados con la inversión histórica 2017-2026) y con los programas sectoriales (fitosanitario y proyectos)",
                "Meta mínima + Asignación adicional",
                "Instrumentos ya definidos para 2027",
                "Recursos del Plan Nacional que se ejecutan mediante la formulación de proyectos",
            ],
        })
        notas.to_excel(w, sheet_name="Resumen", index=False)
        wr = w.sheets["Resumen"]
        for c in wr[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = verde
        for fila in wr.iter_rows(min_row=2, max_row=wr.max_row):
            fila[1].number_format = '"$" #,##0'
            fila[2].alignment = Alignment(wrap_text=True, vertical="top")
        wr.column_dimensions["A"].width = 44
        wr.column_dimensions["B"].width = 20
        wr.column_dimensions["C"].width = 90


def main() -> int:
    t = construir()
    escribir(t)
    tot = t.iloc[-1]
    print(f"Salida: {SALIDA.relative_to(ROOT)}")
    for c in t.columns[2:]:
        print(f"  {c:40s} ${tot[c]:>18,.0f}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
