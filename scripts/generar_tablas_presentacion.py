#!/usr/bin/env python
r"""
Tablas de la presentación en Canva, listas para copiar desde Excel y pegar como tabla editable.

Una hoja por diapositiva, con el formato de la presentación (encabezado azul oscuro, letra
blanca en negrilla, filas blancas, fila de total azul). La tabla empieza en A1 para que se
seleccione y copie fácil: en Canva, pegar (Ctrl+V) crea una tabla editable.

  D38 / D39  Paso 5 Asignación modelo de distribución (parte 1 y 2)
  D40 / D41  Paso 6 Validación de entregable final por departamentos (parte 1 y 2)
  D42        Paso 6 Validación final por regiones
  D44 / D45  Asignación final (proyectos formulados, parte 1 y 2)

Salida: entregables/Tablas_presentacion_Canva.xlsx
        entregables/Tablas_presentacion_Canva.pptx (diapositivas 40-47 con tablas nativas, ver presentacion_pptx.py)
Uso:    python scripts/generar_tablas_presentacion.py
"""
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
SALIDA = ROOT / "entregables" / "Tablas_presentacion_Canva.xlsx"
AZUL = "1D3C8F"
GRIS_LINEA = "D9D9D9"
NOMBRES = {
    "ANTIOQUIA": "Antioquia", "ARAUCA": "Arauca", "ATLANTICO": "Atlántico", "BOLIVAR": "Bolívar",
    "BOYACA": "Boyacá", "CALDAS": "Caldas", "CAQUETA": "Caquetá", "CASANARE": "Casanare", "CAUCA": "Cauca",
    "CESAR": "Cesar", "CHOCO": "Chocó", "CORDOBA": "Córdoba", "CUNDINAMARCA": "Cundinamarca",
    "GUAVIARE": "Guaviare", "HUILA": "Huila", "LA GUAJIRA": "La Guajira", "MAGDALENA": "Magdalena",
    "META": "Meta", "NARIÑO": "Nariño", "NORTE DE SANTANDER": "Norte de Santander", "PUTUMAYO": "Putumayo",
    "QUINDIO": "Quindío", "RISARALDA": "Risaralda", "SANTANDER": "Santander", "SUCRE": "Sucre",
    "TOLIMA": "Tolima", "VALLE DEL CAUCA": "Valle del Cauca",
}
REGIONES = {"CARIBE": "Caribe", "PACIFICA": "Pacífica", "EJE CAFETERO Y ANTIOQUIA": "Eje Cafetero y Antioquia",
            "CENTRAL": "Central", "LLANOS / ORINOQUIA": "Llanos / Orinoquía", "AMAZONIA": "Amazonía"}
PESOS = '"$" #,##0'


def hoja(wb, nombre, df, formatos, total=None, anchos=None):
    """formatos: lista de formatos por columna (None = texto). total: fila final opcional."""
    ws = wb.create_sheet(nombre)
    ws.append(list(df.columns))
    for fila in df.itertuples(index=False):
        ws.append(list(fila))
    if total is not None:
        ws.append(total)
    linea = Side(style="thin", color=GRIS_LINEA)
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor=AZUL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    for r in range(2, ws.max_row + 1):
        es_total = total is not None and r == ws.max_row
        for j, fmt in enumerate(formatos, 1):
            c = ws.cell(r, j)
            c.font = Font(name="Arial", size=10, bold=es_total, color="FFFFFF" if es_total else "262626")
            c.border = Border(bottom=linea)
            if es_total:
                c.fill = PatternFill("solid", fgColor=AZUL)
            if fmt:
                c.number_format = fmt
                c.alignment = Alignment(horizontal="right")
    for j, a in enumerate(anchos or [22] + [18] * (len(formatos) - 1), 1):
        ws.column_dimensions[get_column_letter(j)].width = a
    return ws


def main() -> int:
    R = ROOT / "data" / "results"
    t5 = pd.read_csv(R / "evidencia" / "t5_asignacion_final_modelo_C7.csv").sort_values("Departamento")
    v = pd.read_csv(R / "07_validacion_modelo.csv").sort_values("Departamento")
    e8 = pd.read_excel(ROOT / "results" / "tabla_proyectos_formulados_2027.xlsx", sheet_name="Proyectos formulados")
    reg = pd.read_excel(ROOT / "results" / "tabla_proyectos_formulados_2027.xlsx", sheet_name="Resumen por región")

    wb = Workbook()
    wb.remove(wb.active)

    # D09 Parámetros de funcionamiento (Param_Func del libro vigente)
    import sys
    sys.path.insert(0, str(ROOT))
    from src.config import PARAM_FUNC_PATH, leer_excel_seguro
    pf = leer_excel_seguro(PARAM_FUNC_PATH, sheet_name="Param_Func", header=None)
    filas = []  # filas (A)…(F) hasta «Valor neto de inversión»; (F) = reserva que no se reinvierte (Corrida 11)
    for i in range(1, len(pf)):
        etq, val = pf.iloc[i, 3], pf.iloc[i, 4]
        if not isinstance(etq, str) or pd.isna(val):
            continue
        etq = " ".join(etq.replace("\n", " ").split())
        if etq.upper().startswith("(F)"):
            etq = "(F) Reserva del Fondo (no se reinvierte)"
        filas.append((etq, float(val)))
        if etq.lower().startswith("valor neto de inversi"):
            break
    con_f = any(e.startswith("(F)") for e, _ in filas)
    d9 = pd.DataFrame(filas[:-1], columns=["Descripción", "Valor"])
    hoja(wb, "D09 Parámetros", d9, [None, PESOS],
         total=["Valor neto disponible de inversión 2027 (A+B+C-D-E" + ("-F)" if con_f else ")"), filas[-1][1]], anchos=[70, 24])

    # T5
    d5 = pd.DataFrame({
        "Departamento": t5["Departamento"].str.upper(),
        "Recaudo_2027": t5["Recaudo_2027"], "Recaudo_Domicilio": t5["Recaudo_Domicilio"],
        "Piso_Legal_50": t5["Piso_Legal_50"], "Share_modelo_paso4": t5["share_modelo"],
        "Monto_Modelo_Bruto": t5["Monto_Modelo_Bruto"],
        "Excedente": t5["Monto_Final"] - t5["Piso_Legal_50"], "Monto_Final": t5["Monto_Final"],
    })
    f5 = [None, PESOS, PESOS, PESOS, "0.000000", PESOS, PESOS, PESOS]
    tot5 = ["TOTAL NACIONAL"] + [d5[c].sum() for c in d5.columns[1:]]
    corte = list(d5["Departamento"]).index("HUILA")
    hoja(wb, "D38 Paso 5 (1 de 2)", d5.iloc[:corte], f5)
    hoja(wb, "D39 Paso 5 (2 de 2)", d5.iloc[corte:], f5, total=tot5)

    # T6
    d6 = pd.DataFrame({
        "Departamento": v["Departamento"].str.upper(),
        "Inv_Real_2026": v["Inv_Real_2026"], "Inv_Real_2026_Escalado": v["Inv_Real_2026_Escalado"],
        "Monto_Modelo_Promedio": v["Monto_Modelo_Promedio"], "Monto_Final": v["Monto_Final"],
        "Error_Modelo_Promedio": v["Error_Modelo_Promedio"], "Error_Final": v["Error_Final"],
        "PNFH": v["PNFH"], "Fitosanitario": v["Fitosanitario"], "Proyectos": v["Proyectos"],
    })
    f6 = [None, PESOS, PESOS, PESOS, PESOS, "0.00", "0.00", PESOS, PESOS, PESOS]
    tot6 = ["TOTAL NACIONAL"] + [d6[c].sum() for c in d6.columns[1:5]] + ["", ""] + [d6[c].sum() for c in d6.columns[7:]]
    corte = (len(d6) + 1) // 2   # mitad de los departamentos en cada diapositiva
    hoja(wb, "D40 Paso 6 (1 de 2)", d6.iloc[:corte], f6)
    hoja(wb, "D41 Paso 6 (2 de 2)", d6.iloc[corte:], f6, total=tot6)

    # Regiones (igual que en la presentación)
    dr = reg[reg["Región"] != "Total"].copy()
    tr = reg[reg["Región"] == "Total"].iloc[0]
    dr42 = pd.DataFrame({
        "Región": dr["Región"].map(REGIONES).fillna(dr["Región"]),
        "Meta mínima de inversión": dr["Meta mínima de inversión (50 %)"],
        "Valor disponible para invertir": dr["Pendiente por formular"],
        "Total formulado": dr["Total formulado"],
        "Cumplimiento meta mínima de inversión": dr["Cumplimiento meta mínima"],
    })
    hoja(wb, "D42 Regiones", dr42, [None, PESOS, '"$" #,##0;-"$" #,##0', PESOS, "0%"],
         total=["TOTAL NACIONAL", tr["Meta mínima de inversión (50 %)"], tr["Pendiente por formular"],
                tr["Total formulado"], tr["Cumplimiento meta mínima"]], anchos=[28, 24, 24, 24, 18])

    # Asignación final (E8)
    cols_proy = list(e8.columns[e8.columns.get_loc("Proyección de inversión 2027") + 1:e8.columns.get_loc("Total formulado")])
    det = e8[e8["Departamento"] != "Total"]
    tot8 = e8[e8["Departamento"] == "Total"].iloc[0]
    d8 = pd.DataFrame({"Departamento": det["Departamento"].map(NOMBRES).fillna(det["Departamento"]),
                       "Meta mínima de inversión": det["Meta mínima de inversión (50 %)"],
                       "Proyección 2027": det["Proyección de inversión 2027"]})
    for c in cols_proy:
        d8[c.replace("Arándanos DT-TR0020", "Arándanos").replace("Reservorios Valle y Antioquia",
                                                                 "Tanques Valle y Antioquia")] = det[c]
    d8["Total formulado"] = det["Total formulado"]
    d8["Valor disponible para invertir"] = det["Por formular (resta directa)"]
    f8 = [None] + [PESOS] * (d8.shape[1] - 1)
    tot8f = ["TOTAL NACIONAL", tot8["Meta mínima de inversión (50 %)"], tot8["Proyección de inversión 2027"]] + \
            [tot8[c] for c in cols_proy] + [tot8["Total formulado"], tot8["Por formular (resta directa)"]]
    corte = list(det["Departamento"]).index("CALDAS")
    hoja(wb, "D44 Asignación final (1 de 2)", d8.iloc[:corte], f8, anchos=[20] + [15] * (d8.shape[1] - 1))
    hoja(wb, "D45 Asignación final (2 de 2)", d8.iloc[corte:], f8, total=tot8f, anchos=[20] + [15] * (d8.shape[1] - 1))

    ins = wb.create_sheet("Cómo pegar en Canva", 0)
    for i, txt in enumerate([
        "1. Abra la hoja de la diapositiva (D40 a D47, y D44A = diapositiva nueva de totales después de la 44). La tabla empieza en la celda A1 y ya viene ordenada.",
        "2. Seleccione toda la tabla (clic en A1 y Ctrl+Shift+Fin) y cópiela (Ctrl+C).",
        "3. En Canva, abra la diapositiva y pegue (Ctrl+V): queda como tabla nativa, igual que las diapositivas 28 y 37.",
        "4. Borre la imagen o la tabla anterior y ajuste el tamaño de la tabla al panel.",
        "No pida a Claude que arme las tablas en Canva: la conexión no crea tablas, solo cajas de texto o imágenes.",
        "Regenerar este archivo después de cada corrida: python scripts\\generar_tablas_presentacion.py",
    ], 1):
        ins.cell(i, 1, txt).font = Font(name="Arial", size=11)
    ins.column_dimensions["A"].width = 120
    # Diapositivas 40-47: las mismas tablas del PowerPoint (orden, columnas y colores), una hoja por
    # diapositiva. Copiar desde A1 y pegar en Canva crea la tabla nativa, como en las diapositivas 28 y 37.
    pptx = None
    try:
        import presentacion_pptx as pp
        nums = [int(p.stem.split("_")[1]) for p in (ROOT / "corridas").glob("corrida_*.json")]
        pptx = pp.generar(SALIDA.with_suffix(".pptx"), t5, v, e8, reg, NOMBRES, REGIONES, max(nums) if nums else None)
        for ws in [w for w in wb.worksheets if w.title[:3] in ("D38", "D39", "D40", "D41", "D42", "D44", "D45")]:
            wb.remove(ws)
        for nombre_hoja, enc, filas, vals, col, (vmin, vmax), total in pp.REGISTRO:
            hoja_canva(wb, nombre_hoja, enc, filas, vals, col, vmin, vmax, total, pp)
    except ImportError:
        print("  (Sin python-pptx: quedan las hojas anteriores y no se generó el PowerPoint. "
              "Instale con: python -m pip install python-pptx)")

    SALIDA.parent.mkdir(parents=True, exist_ok=True)
    wb.save(SALIDA)
    print(SALIDA)
    for ws in wb.worksheets[1:]:
        print(f"  {ws.title}: {ws.max_row - 1} filas x {ws.max_column} columnas")
    if pptx:
        print(pptx)
    return 0


def hoja_canva(wb, nombre, enc, filas, vals, col, vmin, vmax, total, pp):
    """Hoja con el formato de las diapositivas: encabezado azul, filas alternas, columna de orden en degradé."""
    ws = wb.create_sheet(nombre)
    linea = Side(style="thin", color="D9D9D9")
    ws.append([e + (" ▼" if j == col else "") for j, e in enumerate(enc)])
    for f in filas:
        ws.append(f)
    if total:
        ws.append(total)
    for c in ws[1]:
        c.font = Font(name="Open Sans", bold=True, color="FFFFFF", size=10)
        c.fill = PatternFill("solid", fgColor=pp.AZUL)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 34
    for i in range(2, ws.max_row + 1):
        es_total = total is not None and i == ws.max_row
        for j in range(1, len(enc) + 1):
            c = ws.cell(i, j)
            c.border = Border(bottom=linea)
            c.alignment = Alignment(horizontal="left" if j == 1 else "right", vertical="center")
            if es_total:
                c.font = Font(name="Open Sans", bold=True, color="FFFFFF", size=10)
                c.fill = PatternFill("solid", fgColor=pp.AZUL)
            elif j - 1 == col:
                v = vals[i - 2]
                frac = 0.0 if vmax == vmin else max(0.0, min(1.0, (v - vmin) / (vmax - vmin)))
                c.font = Font(name="Open Sans", bold=True, size=10, color="FFFFFF" if frac > 0.45 else pp.TEXTO)
                c.fill = PatternFill("solid", fgColor=pp._mezcla(frac))
            else:
                c.font = Font(name="Open Sans", size=10, color=pp.TEXTO)
                c.fill = PatternFill("solid", fgColor=pp.CEBRA if i % 2 == 1 else "FFFFFF")
    ws.column_dimensions["A"].width = 26
    for j in range(2, len(enc) + 1):
        ws.column_dimensions[get_column_letter(j)].width = 18
    return ws


if __name__ == "__main__":
    raise SystemExit(main())
