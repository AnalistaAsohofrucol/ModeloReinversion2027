#!/usr/bin/env python
r"""
Tabla de presentación: proyección de inversión 2027 frente a proyectos formulados (paso E8).

NO modifica la cascada (T5/T6). Toma la asignación final del modelo y la compara con
los proyectos de inversión 2027 formulados (data/Proyectos_formulados_2027.xlsx):

  Columnas A-F : iguales a results/tabla_inversion_departamental_2027.xlsx.
  Proyectos    : una columna por «Columna en la tabla» del archivo de entrada, en su orden.
                 - Plan Nacional: valor del Plan repartido con la distribución territorial del
                   Plan (hoja Plan_Nacional_pct; normalizada a 100 %; departamentos ausentes = $0;
                   Urabá se suma a Antioquia). Si la hoja no existe, en proporción al PNFH de la cascada.
                 - Fitosanitario: reparto del modelo (debe coincidir con el total del archivo).
                 - Demás: valor por departamento del archivo de entrada.
  Total formulado
  Por formular                           = máx(0, Proyección − Total formulado)
  Inversión adicional del Plan Nacional  = máx(0, Total formulado − Proyección)
  (Pendiente neto por formular = Por formular − Inversión adicional = Proyección − Formulado)

Hojas:
  «Proyectos formulados»   tabla por departamento (para el informe)
  «Resumen por región»     Región, Meta mínima, Pendiente por formular, Total formulado, Cumplimiento
  «Referencia interna»     PNFH asignado por el modelo, inversión del Plan sugerida por el modelo,
                           Plan Nacional vigente, diferencia y semáforo (uso interno, no para el informe)
  «Notas»

Salida: results/tabla_proyectos_formulados_2027.xlsx
Uso:    python scripts/generar_tabla_proyectos_formulados.py
"""
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))
from src.config import BOLSA_2027, PROYECTOS_FORMULADOS_PATH, leer_excel_seguro  # noqa: E402
from src.wrangling import clean_depto_name  # noqa: E402
import generar_tabla_inversion_departamental as base  # noqa: E402

ASIGNACION = ROOT / "data" / "results" / "05_asignacion_final.csv"
SALIDA = ROOT / "results" / "tabla_proyectos_formulados_2027.xlsx"
BASE = ["Departamento", "Región", "Valor neto disponible 2027", "Meta mínima de inversión (50 %)",
        "Asignación adicional", "Proyección de inversión 2027"]
COL_POR = "Por formular"
COL_ADIC = "Inversión adicional del Plan Nacional"
COL_SALDO = "Por formular (resta directa)"
COL_NETO = "Pendiente por formular"
SEMAFORO = {  # razón = Plan Nacional vigente / inversión del Plan sugerida por el modelo
    "rojo": ("Plan muy por encima del modelo", "F8CBAD"),
    "amarillo": ("Plan por encima del modelo", "FFE699"),
    "verde": ("En línea con el modelo", "C6EFCE"),
    "azul": ("Oportunidad: el modelo asigna más", "BDD7EE"),
    "gris": ("Sin Plan Nacional", "D9D9D9"),
}


def _clave(nombre: str) -> str:
    t = str(nombre).upper()
    return "ANTIOQUIA" if "URABA" in t or "URABÁ" in t else clean_depto_name(t)


def _pct_plan(deptos: pd.Index) -> pd.Series | None:
    try:
        pct = leer_excel_seguro(PROYECTOS_FORMULADOS_PATH, sheet_name="Plan_Nacional_pct")
    except ValueError:
        return None
    pct = pct[pct.iloc[:, 0].notna() & pd.to_numeric(pct.iloc[:, 1], errors="coerce").notna()].copy()
    pct["k"] = pct.iloc[:, 0].map(_clave)
    s = pct.groupby("k")[pct.columns[1]].sum().astype(float)
    faltan = sorted(set(s.index) - set(deptos))
    if faltan:
        raise ValueError(f"Departamentos del Plan que no están en el modelo: {faltan}")
    s = s.reindex(deptos).fillna(0.0)
    return s / s.sum()


def construir():
    t = base.construir()
    t = t[t["Departamento"] != "Total"][BASE].copy().set_index("Departamento", drop=False)
    asig = pd.read_csv(ASIGNACION).set_index("Departamento")
    pnfh_modelo = (asig["Total_Recibido"] - asig["Fitosanitario"] - asig["Proyectos"]).reindex(t.index)

    proy = leer_excel_seguro(PROYECTOS_FORMULADOS_PATH, sheet_name="Proyectos_2027")
    proy = proy[proy["Proyecto"].notna() & proy["Valor 2027"].notna()].copy()
    columnas = list(dict.fromkeys(proy["Columna en la tabla"]))
    pct = _pct_plan(t.index)

    for col in columnas:
        filas = proy[proy["Columna en la tabla"] == col]
        total = float(filas["Valor 2027"].sum())
        valores = pd.Series(0.0, index=t.index)
        if col == "Plan Nacional":
            valores = pct * total if pct is not None else pnfh_modelo / pnfh_modelo.sum() * total
        elif col == "Fitosanitario":
            valores = asig["Fitosanitario"].reindex(t.index).fillna(0.0)
            if abs(valores.sum() - total) > 1.0:
                raise ValueError(f"Fitosanitario del modelo ({valores.sum():,.2f}) ≠ archivo ({total:,.2f})")
        else:
            for _, f in filas.iterrows():
                d = _clave(f["Departamento"])
                if d not in valores.index:
                    raise ValueError(f"Departamento '{f['Departamento']}' ({col}) no está en el modelo")
                valores[d] += float(f["Valor 2027"])
        t[col] = valores.values

    t["Total formulado"] = t[columnas].sum(axis=1)
    neto = t["Proyección de inversión 2027"] - t["Total formulado"]
    t[COL_POR] = np.maximum(neto, 0.0)
    t[COL_ADIC] = np.maximum(-neto, 0.0)
    # Decisión 9-dic-2026 (desde la Corrida 11): «Por formular» = resta directa (proyección − formulado),
    # con negativos donde lo formulado supera la proyección. Reemplaza el saldo neto proporcional del 4-dic,
    # que reducía al 23,9 % los saldos positivos (Cundinamarca 5.208,6 M → 1.243,1 M). El total no cambia.
    t[COL_SALDO] = neto
    # Posible inversión por línea (orientativa, no mandatoria): share por recaudo en origen
    sh_f = asig["Peso_Frutas_Origen"].reindex(t.index).fillna(0.5) if "Peso_Frutas_Origen" in asig else 0.5
    t["Share frutas"] = sh_f
    t["Share hortalizas"] = 1.0 - t["Share frutas"]
    t["Posible inversión en frutas"] = t["Proyección de inversión 2027"] * t["Share frutas"]
    t["Posible inversión en hortalizas"] = t["Proyección de inversión 2027"] * t["Share hortalizas"]

    if abs(t["Total formulado"].sum() - float(proy["Valor 2027"].sum())) > 1.0:
        raise ValueError("El total formulado no cuadra con el archivo de proyectos")
    if abs(t["Proyección de inversión 2027"].sum() - BOLSA_2027) > 1.0:
        raise ValueError("La proyección no suma la bolsa neta")

    # Referencia interna: semáforo Plan vigente vs inversión del Plan sugerida por el modelo
    plan_total = float(t["Plan Nacional"].sum()) if "Plan Nacional" in t else 0.0
    ref = pd.DataFrame({
        "Departamento": t.index, "Región": t["Región"].values,
        "PNFH asignado por el modelo": pnfh_modelo.values,
        "Plan Nacional sugerido por el modelo": (pnfh_modelo / pnfh_modelo.sum() * plan_total).values,
        "Plan Nacional vigente": t["Plan Nacional"].values if "Plan Nacional" in t else 0.0,
    })
    ref["Diferencia (vigente − sugerido)"] = ref["Plan Nacional vigente"] - ref["Plan Nacional sugerido por el modelo"]
    razon = ref["Plan Nacional vigente"] / ref["Plan Nacional sugerido por el modelo"].replace(0, np.nan)
    ref["Razón vigente / sugerido"] = razon
    ref["Pendiente neto (proyección − formulado)"] = neto.values

    def color(r, v):
        if v == 0:
            return "gris"
        if pd.isna(r) or r > 1.5:
            return "rojo"
        if r > 1.15:
            return "amarillo"
        if r >= 0.85:
            return "verde"
        return "azul"
    ref["Semáforo"] = [color(r, v) for r, v in zip(razon, ref["Plan Nacional vigente"])]
    lectura = {
        "rojo": "El Plan invierte bastante más de lo que sugiere el modelo. Revisar la eficiencia y los resultados de la "
                "inversión antes de crecerla; mantener la base si hay casos exitosos o recaudo que la respalden.",
        "amarillo": "El Plan invierte algo más de lo que sugiere el modelo. Mantener y documentar los resultados que lo justifican.",
        "verde": "La inversión del Plan está en línea con lo que asigna el modelo.",
        "azul": "El modelo asigna más de lo que ejecuta el Plan: priorizar aquí la formulación de nuevos proyectos.",
        "gris": "El Plan no invierte aquí: la asignación del modelo se ejecuta con otros proyectos (fitosanitario, alianzas).",
    }
    ref["Lectura"] = ref["Semáforo"].map(lectura)
    ref["Semáforo"] = ref["Semáforo"].map(lambda k: f"{k.upper()} – {SEMAFORO[k][0]}")

    tot = {"Departamento": "Total", "Región": ""}
    tot.update({c: t[c].sum() for c in t.columns[2:]})
    tot["Share frutas"] = tot["Posible inversión en frutas"] / tot["Proyección de inversión 2027"]
    tot["Share hortalizas"] = tot["Posible inversión en hortalizas"] / tot["Proyección de inversión 2027"]
    t = pd.concat([t.reset_index(drop=True), pd.DataFrame([tot])], ignore_index=True)

    det = t[t["Departamento"] != "Total"].copy()
    det[COL_NETO] = det["Proyección de inversión 2027"] - det["Total formulado"]
    reg = det.groupby("Región", sort=False).agg(**{
        "Meta mínima de inversión (50 %)": ("Meta mínima de inversión (50 %)", "sum"),
        COL_NETO: (COL_NETO, "sum"),
        "Total formulado": ("Total formulado", "sum"),
    }).reset_index()
    reg["Cumplimiento meta mínima"] = np.minimum(reg["Total formulado"] / reg["Meta mínima de inversión (50 %)"], 1.0)
    rt = {"Región": "Total", "Meta mínima de inversión (50 %)": reg["Meta mínima de inversión (50 %)"].sum(),
          COL_NETO: reg[COL_NETO].sum(), "Total formulado": reg["Total formulado"].sum()}
    rt["Cumplimiento meta mínima"] = min(rt["Total formulado"] / rt["Meta mínima de inversión (50 %)"], 1.0)
    reg = pd.concat([reg, pd.DataFrame([rt])], ignore_index=True)

    rtot = {"Departamento": "Total", "Región": ""}
    rtot.update({c: ref[c].sum() for c in ["PNFH asignado por el modelo", "Plan Nacional sugerido por el modelo",
                                          "Plan Nacional vigente", "Diferencia (vigente − sugerido)",
                                          "Pendiente neto (proyección − formulado)"]})
    ref = pd.concat([ref, pd.DataFrame([rtot])], ignore_index=True)
    return t, reg, ref, columnas


def _formato(ws, primera_monetaria: int, anchos: list[int], pct_cols=(), texto_cols=()) -> None:
    verde = PatternFill("solid", fgColor="1E6B34")
    gris = PatternFill("solid", fgColor="EAF2EC")
    linea = Side(style="thin", color="00B050")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = verde
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 48
    for fila in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for j, c in enumerate(fila):
            if j in texto_cols:
                c.alignment = Alignment(wrap_text=True, vertical="top")
            elif j in pct_cols:
                c.number_format = "0.0%" if j != 7 else "0.00"
            elif j >= primera_monetaria:
                c.number_format = '"$" #,##0;[Red]-"$" #,##0'
            c.border = Border(bottom=linea)
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
        c.fill = gris
        c.border = Border(top=Side(style="double", color="1E6B34"))
    for j, a in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(j)].width = a
    ws.freeze_panes = ws.cell(2, primera_monetaria + 1)


def _escribir_en(t, reg, ref, ruta: Path) -> None:
    with pd.ExcelWriter(ruta, engine="openpyxl") as w:
        t.to_excel(w, sheet_name="Proyectos formulados", index=False)
        _formato(w.sheets["Proyectos formulados"], 2, [22, 26] + [18] * (t.shape[1] - 2))
        wp = w.sheets["Proyectos formulados"]
        for nombre in ("Share frutas", "Share hortalizas"):
            j = list(t.columns).index(nombre) + 1
            for r in range(2, wp.max_row + 1):
                wp.cell(r, j).number_format = "0.0%"
        reg.to_excel(w, sheet_name="Resumen por región", index=False)
        ws = w.sheets["Resumen por región"]
        _formato(ws, 1, [28, 22, 22, 22, 16])
        for r in range(2, ws.max_row + 1):
            ws.cell(r, 5).number_format = "0.0%"
        ref.to_excel(w, sheet_name="Referencia interna", index=False)
        wr = w.sheets["Referencia interna"]
        _formato(wr, 2, [22, 24, 20, 20, 20, 20, 12, 20, 34, 70], texto_cols=(8, 9))
        for r in range(2, wr.max_row + 1):
            wr.cell(r, 7).number_format = "0.00"
            sem = str(wr.cell(r, 9).value or "")
            for k, (_, colr) in SEMAFORO.items():
                if sem.upper().startswith(k.upper()):
                    wr.cell(r, 9).fill = PatternFill("solid", fgColor=colr)
        n = wr.max_row + 2
        notas_ref = [
            "USO INTERNO. La distribución vigente del Plan Nacional es la realidad operativa; la tabla por región demuestra el "
            "cumplimiento de la meta mínima de inversión (Ley 118 de 1994).",
            "Plan Nacional sugerido por el modelo = PNFH asignado por el modelo a cada departamento, llevado al valor del Plan.",
            "Semáforo según razón vigente / sugerido: rojo > 1,5; amarillo 1,15-1,5; verde 0,85-1,15; azul < 0,85; gris = sin Plan.",
        ]
        for i, txt in enumerate(notas_ref):
            wr.cell(n + i, 1, txt).font = Font(italic=True)

        notas = pd.DataFrame({"Nota": [
            "Tabla de presentación: no modifica la metodología de cascada (T5/T6) del modelo.",
            "Columnas A-F = tabla de inversión departamental 2027 (meta mínima + asignación adicional = proyección).",
            "Plan Nacional: valor del Plan repartido con su distribución territorial (hoja Plan_Nacional_pct de "
            "data/Proyectos_formulados_2027.xlsx); departamentos sin Plan = $0; Antioquia incluye Urabá.",
            "Fitosanitario: reparto del modelo. Demás proyectos: valor por departamento del archivo de entrada.",
            "Por formular = proyección − formulado cuando es positivo. Inversión adicional del Plan Nacional = formulado − "
            "proyección cuando es positivo: territorios donde el Plan, por su experiencia y base de productores atendidos, "
            "invierte por encima de lo asignado por el modelo.",
            "Pendiente neto por formular (total) = Por formular − Inversión adicional = Proyección − Total formulado.",
            "Por formular (resta directa) = Proyección − Total formulado por departamento. Un valor negativo indica que los "
            "proyectos formulados superan la proyección del departamento; la suma es el pendiente neto.",
            "Cumplimiento meta mínima = Total formulado / Meta mínima, con tope en 100 %.",
            "Share frutas / hortalizas = participación de frutas y hortalizas en el recaudo en origen del departamento. "
            "Posible inversión en frutas / hortalizas = Proyección 2027 × share: es orientativa, no mandatoria.",
        ]})
        notas.to_excel(w, sheet_name="Notas", index=False)
        w.sheets["Notas"].column_dimensions["A"].width = 130


def escribir(t, reg, ref) -> None:
    from src.excel_seguro import guardar_seguro
    SALIDA.parent.mkdir(parents=True, exist_ok=True)
    guardar_seguro(SALIDA, lambda ruta: _escribir_en(t, reg, ref, ruta))


def main() -> int:
    t, reg, ref, columnas = construir()
    escribir(t, reg, ref)
    tot = t.iloc[-1]
    print(f"Salida: {SALIDA.relative_to(ROOT)}")
    for c in BASE[2:] + columnas + ["Total formulado", COL_POR, COL_ADIC, COL_SALDO]:
        print(f"  {c:38s} ${tot[c]:>18,.0f}")
    print(f"  {'Pendiente neto por formular':38s} ${tot[COL_POR] - tot[COL_ADIC]:>18,.0f}")
    print("  Semáforo:", ref[ref["Departamento"] != "Total"]["Semáforo"].str.split(" – ").str[0].value_counts().to_dict())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
