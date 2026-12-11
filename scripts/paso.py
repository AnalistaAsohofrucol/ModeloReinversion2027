#!/usr/bin/env python
r"""
Ejecuta UN paso del modelo y lo deja documentado en el Excel de la corrida.

Cada paso agrega (o reemplaza) una hoja en corridas/Corrida_<N>.xlsx con:
  - qué hace el paso, el comando, estado y duración;
  - los archivos que produjo, con filas/columnas y si quedaron IGUAL o CAMBIARON
    frente a la referencia de la corrida;
  - una vista previa del archivo principal;
  - las últimas líneas que mostró la terminal.
La hoja «Pasos» lleva el tablero general (estado y resultado de cada paso).

Uso:
    python scripts\paso.py iniciar 6                    # nueva corrida; referencia = estado actual
    python scripts\paso.py iniciar 5 --referencia data\backups\corrida_20261109_212053
    python scripts\paso.py lista                        # muestra los pasos y su estado
    python scripts\paso.py GS1                          # ejecuta un paso (de la corrida más reciente)
    python scripts\paso.py T3 --corrida 5               # ejecuta un paso de una corrida concreta

IMPORTANTE: cierre el Excel de la corrida antes de ejecutar un paso.
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
SCRIPTS = ROOT / "scripts"
CORRIDAS = ROOT / "corridas"
VIGILAR = ["data/processed", "data/results", "results"]
IGNORAR = ("backups", "backup_", "comparacion_corridas")
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(SCRIPTS))

# código, script (o _interno), argumentos, para qué sirve, archivo principal para la vista previa
PASOS = [
    ("GV", "excluir_recaudo_sin_alcance.py", [], "Corrida 12: saca a Guaviare (sin recaudo por domicilio ni inversión programada 2027). Su recaudo atribuido por SIPSA ($8,7 M) se reparte entre los demás departamentos de origen con las mismas participaciones SIPSA. Escribe la hoja Proyeccion_Recaudo_GS_C12.", "results/recaudo_sin_guaviare_2027.xlsx"),
    ("CEA", "incorporar_recaudador_cea.py", [], "Corrida 13: suma el recaudador CEA (sede Atlántico, solo mango). Retira de Atlántico su recaudo de $293.947.653 y lo lleva a los departamentos de origen que reporta; Urabá va a Antioquia y lo de Bogotá se reparte con el SIPSA de frutas. Escribe la hoja Proyeccion_Recaudo_GS_C13.", "results/recaudo_gs_cea_2027.xlsx"),
    ("GS1", "analisis_gs_2027.py", [], "Fase 1a GS: vector corregido variantes A/B (partía del modelo sin corregir). Hoy se detiene a propósito: la corrección ya está aplicada.", None),
    ("GS2", "segmentacion_gs_2027.py", [], "Segmenta el recaudo de Grandes Superficies por recaudador, región y línea (frutas/hortalizas/otros).", "data/results/analisis_gs/gs_segmentacion_totales_2027.csv"),
    ("GS3", "analisis_gs_sipsa_2027.py", [], "Fase 3a GS: variante C, redistribuye el recaudo-origen de Bogotá según abastecimiento SIPSA (67 chequeos).", "data/results/analisis_gs/gs_correccion_2027_GS_C.csv"),
    ("GS4", "_verificar_gs_c", [], "Verifica que el vector GS_C recién calculado sea igual al que usa el modelo (hoja Proyeccion_Recaudo_GS_C). Si es igual, no hace falta reaplicar la corrección.", None),
    ("DOM", "generar_domicilio_oficial.py", [], "Arma el recaudo por domicilio 2027 del modelo desde la hoja oficial del piso (Proyeccion_Recaudo_GS_C13, con CEA) para que cuadre con $62.078.637.796.", "data/Proyeccion_recaudo_domicilio_GS_C_2027_oficial.xlsx"),
    ("P0", "proyectar_origen_2027.py", ["--skip-plots"], "Proyecta a 2027 el recaudo en origen por departamento (OLS), frutas y hortalizas.", "results/proyeccion_origen_2027/proyeccion_origen_total.csv"),
    ("P1", "regenerate_ml_dataset.py", [], "Une SIPSA, recaudo domicilio y origen, producción EVA e inversión histórica. Limpia la llave de departamento y deja 26 departamentos (sin Guaviare desde la Corrida 12).", "data/processed/ml_dataset_features.csv"),
    ("P2", "generar_datasets_escenarios.py", [], "Agrega IPM (DANE) y Desempeño Institucional (DNP) y calcula el Índice de Equidad S1, C4 y C7.", "data/processed/ml_dataset_features_C7.csv"),
    ("T1", "preparar_dataset_share.py", ["--dataset", "data/processed/ml_dataset_features_C7.csv"], "Participación histórica (target_share), outliers (IQR/z) y winsorización.", "data/processed/dataset_share.csv"),
    ("T2", "modelo_ridge_share.py", [], "Modelo 1: Ridge con validación LOOCV sobre el log-share.",
     ["data/results/evidencia/t2_loocv_ridge_por_depto.csv", "data/results/evidencia/t2_metricas_ridge.csv",
      "data/results/evidencia/t2_coeficientes_ridge.csv"]),
    ("T3", "modelo_rf_share.py", [], "Modelo 2: Random Forest podado con LOOCV e importancia de variables.",
     ["data/results/evidencia/t3_loocv_rf_por_depto.csv", "data/results/evidencia/t3_metricas_rf.csv",
      "data/results/evidencia/t3_consistencia_ridge_rf.csv", "data/results/evidencia/t3_importancia_permutacion.csv"]),
    ("T4", "contraste_share_vs_indice.py", [], "Promedia Ridge y RF y lo contrasta con el índice heredado.",
     ["data/results/evidencia/t4_comparacion_por_depto.csv", "data/results/evidencia/t4_metricas_contraste.csv",
      "data/results/evidencia/t4_casos_bandera.csv"]),
    ("T5", "aplicar_restricciones.py", [], "Cascada 2027: Fitosanitario → Proyectos → PNFH (piso 50% + equidad + fomento) → Otros.",
     ["data/results/evidencia/t5_asignacion_final_modelo.csv", "data/results/evidencia/t5_metricas_restricciones.csv"]),
    ("T6", "generar_entregable_final.py", [], "Asignación final y validación por departamento. Guarda copias con sufijo _C7.", "data/results/05_asignacion_final.csv"),
    ("Q1", "contraste_2026.py", [], "Contraste de la asignación 2027 contra la inversión real 2026.", "data/results/07_contraste_2026.csv"),
    ("E0", "_exportar_dataset_share", [], "Actualiza results/dataset_share_C7.xlsx desde el CSV oficial.", "results/dataset_share_C7.xlsx"),
    ("E1", "generar_desglose_indice_equidad.py", [], "Desglose del Índice de Equidad C7 por departamento y componente.", "results/desglose_indice_equidad_C7.xlsx"),
    ("E2", "generar_desglose_asignacion.py", [], "Desglose de la asignación final por rubro.", "results/desglose_asignacion_2027.xlsx"),
    ("E3", "generar_comparativo_2027_vs_2026.py", [], "Comparativo 2027 vs 2026 por departamento.", "results/comparativo_2027_vs_2026_actualizado.xlsx"),
    ("E4", "generar_comparativo_asignacion.py", [], "Comparativo de asignación 2027 vs 2026 (total, PNFH, KPI).", "data/results/comparativo_asignacion_2027_vs_2026.xlsx"),
    ("E5", "generar_recaudo_gs_antes_despues.py", [], "Recaudo de Grandes Superficies antes y después de la corrección.", "results/recaudo_gs_antes_despues_2027.xlsx"),
    ("E6", "generar_evidencia_organizada.py", [], "Paquetes de evidencia núcleo y soporte (empaqueta todo lo anterior).", "results/evidencia_nucleo_2027.xlsx"),
    ("E7", "generar_tabla_inversion_departamental.py", [], "Tabla de presentación: valor neto disponible, meta mínima (50 %), asignación adicional, proyección 2027 y su ejecución (ya formulado / por formular). Hoja 'Detalle técnico' con la composición de la asignación adicional.", "results/tabla_inversion_departamental_2027.xlsx"),
    ("PN", "suavizar_plan_nacional.py", [], "Plan Nacional ajustado: los departamentos que formulan más que su proyección ceden exactamente su exceso; Cundinamarca recibe hasta quedar con $1.243 M por formular y el resto va a los departamentos con Plan y pendiente positivo. Ningún pendiente queda negativo. Solo cambia los porcentajes del Plan en la copia _C11 de proyectos formulados.",
     ["data/Proyectos_formulados_2027_C11.xlsx::Suavizado"]),
    ("E8", "generar_tabla_proyectos_formulados.py", [], "Tabla de presentación: proyección 2027 frente a proyectos formulados (Plan Nacional $33.438,9 M, Fitosanitario, reservorios, Analdex, Promigas, Arándanos), pendiente por formular y resumen por región. No modifica la cascada.",
     ["results/tabla_proyectos_formulados_2027.xlsx::Proyectos formulados",
      "results/tabla_proyectos_formulados_2027.xlsx::Resumen por región",
      "results/tabla_proyectos_formulados_2027.xlsx::Referencia interna"]),
    ("Q2", "verify_results.py", [], "Verifica que los archivos existan y que las sumas cuadren.", None),
    ("Q3", "run_tests.py", [], "Pruebas automáticas: invariantes legales y de datos.", None),
]
CODIGOS = [p[0] for p in PASOS]

VERDE = PatternFill("solid", fgColor="1F5C3A")
GRIS = PatternFill("solid", fgColor="EAF2EC")
BORDE = Border(*(Side(style="thin", color="BBBBBB"),) * 4)
COLORES = {"Hecho": "C6EFCE", "Error": "FFC7CE", "Pendiente": "FFEB9C", "No aplica": "DDEBF7"}


# ── utilidades ───────────────────────────────────────────────────────────────

def _cfg_path(n: int) -> Path:
    return CORRIDAS / f"corrida_{n}.json"


def _xlsx_path(n: int) -> Path:
    return CORRIDAS / f"Corrida_{n}.xlsx"


def _corrida_reciente() -> int:
    nums = [int(p.stem.split("_")[1]) for p in CORRIDAS.glob("corrida_*.json")]
    if not nums:
        sys.exit("No hay corridas iniciadas. Use: python scripts\\paso.py iniciar <N>")
    return max(nums)


def _snapshot() -> dict[str, float]:
    out = {}
    for rel in VIGILAR:
        for p in (ROOT / rel).rglob("*"):
            r = p.relative_to(ROOT).as_posix()
            if p.is_file() and not any(x in r for x in IGNORAR):
                out[r] = p.stat().st_mtime
    return out


def _comparar_csv(a: Path, b: Path) -> tuple[str, str]:
    try:
        A, B = pd.read_csv(a), pd.read_csv(b)
    except Exception as e:  # noqa: BLE001
        return "?", f"no se pudo leer: {e}"
    if len(A) != len(B):
        return "CAMBIÓ", f"filas {len(A)} → {len(B)}"
    cambian = []
    for c in [c for c in A.columns if c in B.columns]:
        x, y = A[c], B[c]
        if x.dtype.kind in "fi" and y.dtype.kind in "fi":
            xv, yv = x.to_numpy(float), y.to_numpy(float)
            d = np.nanmax(np.abs(xv - yv)) if np.isfinite(xv - yv).any() else 0.0
            esc = max(1.0, float(np.nanmax(np.abs(xv))) if np.isfinite(xv).any() else 1.0)
            if d > 1e-6 * esc or (x.isna() != y.isna()).any():
                cambian.append(f"{c} (dif máx {d:,.4g})")
        elif not (x.astype(object).fillna("").astype(str).to_numpy()
                  == y.astype(object).fillna("").astype(str).to_numpy()).all():
            cambian.append(f"{c} (texto)")
    extra = sorted(set(A.columns) ^ set(B.columns))
    if extra:
        cambian.append("columnas distintas: " + ", ".join(extra))
    return ("IGUAL", "") if not cambian else ("CAMBIÓ", "; ".join(cambian[:8]))


def _leer_tabla(ruta: Path) -> pd.DataFrame | None:
    """Lee un CSV o un Excel. Acepta 'archivo.xlsx::Hoja' para leer una hoja concreta."""
    hoja = 0
    if "::" in str(ruta):
        txt, hoja = str(ruta).split("::", 1)
        ruta = Path(txt)
    try:
        if ruta.suffix.lower() == ".csv":
            return pd.read_csv(ruta)
        if ruta.suffix.lower() == ".xlsx":
            return pd.read_excel(ruta, sheet_name=hoja)
    except Exception:  # noqa: BLE001
        return None
    return None


# ── pasos internos ───────────────────────────────────────────────────────────

def _verificar_gs_c() -> tuple[int, str, pd.DataFrame]:
    from src.parametros_2027 import cargar_recaudo_2027
    from src.wrangling import clean_depto_name
    v = pd.read_csv(ROOT / "data/results/analisis_gs/gs_correccion_2027_GS_C.csv")
    v["k"] = v["Departamento"].map(clean_depto_name)
    h = cargar_recaudo_2027(hoja="Proyeccion_Recaudo_GS_C")
    h["k"] = h["Departamento"].map(clean_depto_name)
    t = v[["k", "Recaudo_corregido_C"]].merge(h[["k", "Recaudo_2027"]], on="k", how="outer")
    t.columns = ["Departamento", "Vector_GS_C_recalculado", "Hoja_GS_C_que_usa_el_modelo"]
    t["Diferencia"] = t["Vector_GS_C_recalculado"] - t["Hoja_GS_C_que_usa_el_modelo"]
    t.loc[len(t)] = ["TOTAL", t.iloc[:, 1].sum(), t.iloc[:, 2].sum(), t["Diferencia"].sum()]
    dmax = float(t["Diferencia"].abs().iloc[:-1].max())
    ok = dmax <= 1.0
    msg = (f"IGUAL: diferencia máxima ${dmax:,.2f}. No hace falta reaplicar la corrección GS."
           if ok else f"DIFERENTE: diferencia máxima ${dmax:,.0f}. Habría que reaplicar "
           "aplicar_correccion_gs_c.py y aplicar_correccion_gs_ml_c.py (con respaldo).")
    print(msg)
    return (0 if ok else 1), msg, t


def _exportar_dataset_share() -> tuple[int, str, None]:
    ds = pd.read_csv(ROOT / "data/processed/dataset_share_C7.csv")
    ds.to_excel(ROOT / "results/dataset_share_C7.xlsx", index=False)
    msg = f"results/dataset_share_C7.xlsx actualizado ({len(ds)} filas)."
    print(msg)
    return 0, msg, None


def _tabla_p2() -> pd.DataFrame:
    """Muestra cómo entran IPM e índice institucional al Índice de Equidad C7."""
    d = pd.read_csv(ROOT / "data/processed/ml_dataset_features_C7.csv")
    pesos = {"Producción": 0.30, "SIPSA": 0.25, "Fomento": 0.15, "IPM": 0.15, "Institucional": 0.15}
    fom = np.maximum(d["Recaudo_Origen_Antes"] - d["Recaudo_Domicilio"], 0)
    shares = {
        "Producción": d["Produccion_EVAS"] / d["Produccion_EVAS"].sum(),
        "SIPSA": d["Volumen_SIPSA_Total"] / d["Volumen_SIPSA_Total"].sum(),
        "Fomento": fom / fom.sum(),
        "IPM": d["IPM_2025"] / d["IPM_2025"].sum(),
        "Institucional": d["Indice_Institucional"] / d["Indice_Institucional"].sum(),
    }
    t = pd.DataFrame({"Departamento": d["Departamento"],
                      "IPM_2025 (DANE, %)": d["IPM_2025"],
                      "Desempeño institucional (DNP, 0-100)": d["Indice_Institucional"]})
    for k, s in shares.items():
        t[f"share {k}"] = s
    for k, s in shares.items():
        t[f"aporte {k} (×{pesos[k]:.2f})"] = s * pesos[k]
    t["Índice de Equidad C7"] = d["Indice_Equidad"]
    t = t.sort_values("Índice de Equidad C7", ascending=False).reset_index(drop=True)
    t.loc[len(t)] = ["TOTAL", np.nan, np.nan] + [t[c].sum() for c in t.columns[3:]]
    return t


def _copias_c7() -> None:
    """Igual que run_pipeline.py --escenario C7 al terminar T6."""
    import run_pipeline  # noqa: E402
    run_pipeline.renombrar_evidencia("C7")


# ── resumen de una línea por paso ────────────────────────────────────────────

def _resumen(codigo: str) -> str:
    try:
        R = ROOT / "data/results"
        if codigo == "P1":
            d = pd.read_csv(ROOT / "data/processed/ml_dataset_features.csv")
            return f"{len(d)} departamentos; recaudo domicilio ${d['Recaudo_Domicilio'].sum():,.0f}"
        if codigo == "P2":
            d = pd.read_csv(ROOT / "data/processed/ml_dataset_features_C7.csv")
            return f"C7: suma Índice de Equidad {d['Indice_Equidad'].sum():.6f}; IPM sin vacíos: {d['IPM_2025'].notna().sum()}/{len(d)}"
        if codigo == "T2":
            d = pd.read_csv(R / "evidencia/t2_metricas_ridge.csv")
            return "Ridge: " + ", ".join(f"{c}={d[c].iloc[0]:.4f}" for c in d.columns if d[c].dtype.kind == "f")[:200]
        if codigo == "T3":
            d = pd.read_csv(R / "evidencia/t3_metricas_rf.csv")
            return "RF: " + ", ".join(f"{c}={d[c].iloc[0]:.4f}" for c in d.columns if d[c].dtype.kind == "f")[:200]
        if codigo in ("T5", "T6"):
            d = pd.read_csv(R / "05_asignacion_final.csv") if codigo == "T6" else pd.read_csv(R / "evidencia/t5_asignacion_final_modelo.csv")
            cumple = int(d["Cumple_Piso"].sum()) if "Cumple_Piso" in d else "?"
            return f"Total recibido ${d['Total_Recibido'].sum():,.0f}; cumplen piso 50%: {cumple}/{len(d)}"
    except Exception as e:  # noqa: BLE001
        return f"(sin resumen: {e})"
    return ""


# ── Excel ────────────────────────────────────────────────────────────────────

def _escribir_fila(ws, fila: int, valores: list, negrita=False, relleno=None):
    for j, v in enumerate(valores, 1):
        c = ws.cell(fila, j, v)
        c.border = BORDE
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if negrita:
            c.font = Font(bold=True, color="FFFFFF" if relleno is VERDE else "000000")
        if relleno is not None:
            c.fill = relleno


def _crear_libro(n: int, cfg: dict) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Pasos"
    ws["A1"] = f"CORRIDA {n} — Modelo de Reinversión 2027 (escenario C7)"
    ws["A1"].font = Font(bold=True, size=14, color="1F5C3A")
    ws["A2"] = f"Iniciada: {cfg['iniciada']}   |   Referencia para comparar: {cfg['referencia']}"
    ws["A3"] = "Cómo se usa: en la terminal, dentro de la carpeta del modelo:  python scripts\\paso.py <Código>   (cerrar este Excel antes)."
    ws["A3"].font = Font(italic=True)
    cab = ["Orden", "Código", "Comando", "Para qué sirve", "Estado", "Fecha / hora", "Duración (s)",
           "Archivos generados", "Iguales a la referencia", "Cambiaron", "Resultado", "Hoja con el detalle"]
    _escribir_fila(ws, 5, cab, negrita=True, relleno=VERDE)
    for i, (cod, script, args, desc, _) in enumerate(PASOS, 1):
        cmd = f"python scripts\\paso.py {cod}"
        _escribir_fila(ws, 5 + i, [i, cod, cmd, desc, "Pendiente", "", "", "", "", "", "", ""])
    for col, w in zip("ABCDEFGHIJKL", [7, 8, 28, 60, 11, 16, 10, 10, 10, 10, 60, 14]):
        ws.column_dimensions[col].width = w
    rng = f"E6:E{5 + len(PASOS)}"
    for estado, color in COLORES.items():
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{estado}"'],
                                                      fill=PatternFill("solid", fgColor=color)))
    ws.freeze_panes = "C6"
    fin = 7 + len(PASOS)
    ws.cell(fin, 1, "No se ejecutan:").font = Font(bold=True)
    ws.cell(fin + 1, 1, "aplicar_correccion_gs*.py (escriben en los libros de parámetros; solo si GS4 sale DIFERENTE) "
                        "y update_fitosanitario.py (mantenimiento de la hoja Fitosanitario_2027).")
    wb.save(_xlsx_path(n))


def _guardar(wb, ruta: Path) -> Path:
    for intento in range(3):
        try:
            wb.save(ruta)
            return ruta
        except PermissionError:
            if intento == 0:
                print(f"\n>>> El archivo {ruta.name} está abierto en Excel. Ciérrelo; reintento en 10 s...")
            time.sleep(10)
    alterna = ruta.with_name(ruta.stem + f"_{datetime.now():%H%M%S}.xlsx")
    wb.save(alterna)
    print(f">>> No se pudo guardar en {ruta.name}; quedó en {alterna.name}")
    return alterna


def _registrar(n: int, cfg: dict, idx: int, cod: str, desc: str, cmd: str, estado: str, inicio: str,
               dur: float, archivos: list, principal: str | None, salida: list[str],
               tabla_extra: pd.DataFrame | None, mensaje: str) -> Path:
    ruta = _xlsx_path(n)
    for intento in range(30):
        try:
            wb = load_workbook(ruta)
            break
        except PermissionError:
            if intento == 0:
                print(f"\n>>> {ruta.name} está abierto en Excel. Ciérrelo para guardar este paso (espero hasta 5 min)...")
            time.sleep(10)
    else:
        raise PermissionError(f"{ruta.name} sigue abierto en Excel; el paso {cod} corrió pero no quedó registrado.")
    nombre = f"{idx:02d}_{cod}"
    if nombre in wb.sheetnames:
        del wb[nombre]
    ws = wb.create_sheet(nombre)
    ws["A1"] = f"Paso {idx} — {cod}"
    ws["A1"].font = Font(bold=True, size=14, color="1F5C3A")
    info = [("Para qué sirve", desc), ("Comando", cmd), ("Estado", estado), ("Fecha / hora", inicio),
            ("Duración", f"{dur:.1f} s"), ("Resultado", mensaje)]
    for i, (k, v) in enumerate(info, 3):
        ws.cell(i, 1, k).font = Font(bold=True)
        ws.cell(i, 2, v).alignment = Alignment(wrap_text=True, vertical="top")
    ws.cell(5, 2).fill = PatternFill("solid", fgColor=COLORES.get(estado, "FFFFFF"))
    f = 10
    ws.cell(f, 1, "ARCHIVOS QUE PRODUJO ESTE PASO").font = Font(bold=True, color="1F5C3A")
    f += 1
    _escribir_fila(ws, f, ["Archivo", "Filas", "Columnas", "Frente a la referencia", "Qué cambió"], True, VERDE)
    for a in archivos:
        f += 1
        _escribir_fila(ws, f, [a["archivo"], a["filas"], a["cols"], a["estado"], a["detalle"]])
        if a["estado"] == "CAMBIÓ":
            ws.cell(f, 4).fill = PatternFill("solid", fgColor="FFEB9C")
        elif a["estado"] == "IGUAL":
            ws.cell(f, 4).fill = PatternFill("solid", fgColor="C6EFCE")
    if not archivos:
        f += 1
        ws.cell(f, 1, "(no escribió archivos en data/ ni results/)")

    def _volcar(titulo: str, df: pd.DataFrame, f: int) -> int:
        f += 2
        ws.cell(f, 1, titulo).font = Font(bold=True, color="1F5C3A")
        f += 1
        _escribir_fila(ws, f, [str(c) for c in df.columns], True, VERDE)
        for r in df.itertuples(index=False):
            f += 1
            for j, v in enumerate(r, 1):
                if isinstance(v, (np.floating, float)) and not np.isfinite(v):
                    v = None
                elif isinstance(v, np.generic):
                    v = v.item()
                c = ws.cell(f, j, v)
                c.border = BORDE
                if isinstance(v, float):
                    c.number_format = ("#,##0.00" if abs(v) >= 1000 else
                                       "0.0000" if abs(v) >= 0.01 or v == 0 else "0.00000000")
        return f

    if tabla_extra is not None:
        titulo = ("CÓMO SE ARMA EL ÍNDICE DE EQUIDAD C7: valor original → share (valor / suma de 27 deptos) "
                  "→ aporte (share × peso). Índice = suma de aportes; suma total = 1"
                  if cod == "P2" else "TABLA DE VERIFICACIÓN")
        f = _volcar(titulo, tabla_extra, f)
    for arch in ([principal] if isinstance(principal, str) else (principal or [])):
        df = _leer_tabla(ROOT / arch)
        if df is not None:
            f = _volcar(f"TABLA: {arch} ({min(len(df), 60)} de {len(df)} filas, "
                        f"las {df.shape[1]} columnas)", df.iloc[:60], f)
    if cod == "T6":
        f = _volcar_departamentos(ws, cfg, f, _volcar)
    f += 2
    ws.cell(f, 1, "ÚLTIMAS LÍNEAS DE LA TERMINAL").font = Font(bold=True, color="1F5C3A")
    for linea in salida[-40:]:
        f += 1
        ws.cell(f, 1, linea).font = Font(name="Consolas", size=9)
    ws.column_dimensions["A"].width = 58
    for j in range(2, max(ws.max_column, 15) + 1):
        ws.column_dimensions[get_column_letter(j)].width = 18
    ws.column_dimensions["E"].width = 60

    # Tablero
    tp = wb["Pasos"]
    # Ubica la fila del paso por su código (columna B); si el paso es nuevo
    # frente al tablero de esta corrida, inserta su fila en el orden actual.
    fila = next((r for r in range(6, tp.max_row + 1) if tp.cell(r, 2).value == cod), None)
    if fila is None:
        previo = CODIGOS[idx - 2] if idx > 1 else None
        fila_prev = next((r for r in range(6, tp.max_row + 1) if tp.cell(r, 2).value == previo), 5)
        fila = fila_prev + 1
        tp.insert_rows(fila)
        for j, v in enumerate([idx, cod, f"python scripts\\paso.py {cod}", desc], 1):
            c = tp.cell(fila, j, v)
            c.border = BORDE
            c.alignment = Alignment(wrap_text=True, vertical="top")
    iguales = sum(a["estado"] == "IGUAL" for a in archivos)
    cambios = sum(a["estado"] == "CAMBIÓ" for a in archivos)
    for col, v in zip("EFGHIJKL", [estado, inicio, round(dur, 1), len(archivos), iguales, cambios,
                                    mensaje, nombre]):
        tp[f"{col}{fila}"] = v
    tp[f"L{fila}"].hyperlink = f"#'{nombre}'!A1"
    tp[f"L{fila}"].font = Font(color="0563C1", underline="single")
    orden = ["Pasos"] + sorted([s for s in wb.sheetnames if s != "Pasos"])
    wb._sheets = [wb[s] for s in orden]
    return _guardar(wb, ruta)


def _volcar_departamentos(ws, cfg, f, volcar):
    ref = Path(cfg["referencia_abs"]) / "data/results/05_asignacion_final_C7.csv"
    act = ROOT / "data/results/05_asignacion_final.csv"
    if not ref.exists() or not act.exists():
        return f
    a = pd.read_csv(ref).set_index("Departamento")
    b = pd.read_csv(act).set_index("Departamento")
    t = pd.DataFrame({"Total_Recibido_referencia": a["Total_Recibido"],
                      "Total_Recibido_ahora": b["Total_Recibido"].reindex(a.index)})
    t["Diferencia"] = t.iloc[:, 1] - t.iloc[:, 0]
    t["Variación_%"] = t["Diferencia"] / t.iloc[:, 0] * 100
    t = t.reindex(t["Diferencia"].abs().sort_values(ascending=False).index).reset_index()
    t.loc[len(t)] = ["TOTAL", t.iloc[:, 1].sum(), t.iloc[:, 2].sum(), t["Diferencia"].sum(), np.nan]
    return volcar("TOTAL RECIBIDO POR DEPARTAMENTO: referencia vs ahora (ordenado por mayor cambio)", t, f)


# ── comandos ─────────────────────────────────────────────────────────────────

def iniciar(n: int, referencia: str | None) -> None:
    CORRIDAS.mkdir(exist_ok=True)
    sello = datetime.now().strftime("%Y%m%d_%H%M%S")
    if referencia:
        ref = (ROOT / referencia).resolve()
        if not ref.exists():
            sys.exit(f"No existe la referencia {ref}")
    else:
        ref = ROOT / "data" / "backups" / f"antes_corrida_{n}_{sello}"
        for rel in VIGILAR:
            shutil.copytree(ROOT / rel, ref / rel,
                            ignore=lambda d, names: [x for x in names if x in ("backups", "comparacion_corridas") or x.startswith("backup_")])
        print(f"Respaldo del estado actual (referencia): {ref.relative_to(ROOT)}")
    cfg = {"corrida": n, "iniciada": datetime.now().strftime("%Y-%m-%d %H:%M"),
           "referencia": str(ref.relative_to(ROOT)) if ref.is_relative_to(ROOT) else str(ref),
           "referencia_abs": str(ref)}
    _cfg_path(n).write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    if _xlsx_path(n).exists():
        viejo = _xlsx_path(n).with_name(f"Corrida_{n}_anterior_{sello}.xlsx")
        for intento in range(30):
            try:
                _xlsx_path(n).rename(viejo)
                break
            except PermissionError:
                if intento == 0:
                    print(f">>> {_xlsx_path(n).name} está abierto en Excel. Ciérrelo (espero hasta 5 min)...")
                time.sleep(10)
        else:
            sys.exit(f"{_xlsx_path(n).name} sigue abierto en Excel; ciérrelo y repita 'iniciar'.")
        print(f"El Excel anterior quedó como {viejo.name}")
    _crear_libro(n, cfg)
    print(f"Corrida {n} lista: {_xlsx_path(n).relative_to(ROOT)}")
    print(f"Primer paso:  python scripts\\paso.py {CODIGOS[0]}")


def lista(n: int) -> None:
    wb = load_workbook(_xlsx_path(n), read_only=True)
    ws = wb["Pasos"]
    print(f"Corrida {n}")
    for r in ws.iter_rows(min_row=6, max_row=5 + len(PASOS), values_only=True):
        print(f"  {r[0]:>2}. {r[1]:<4} {str(r[4]):<10} {r[10] or ''}")


def ejecutar(n: int, cod: str) -> int:
    cfg = json.loads(_cfg_path(n).read_text(encoding="utf-8"))
    idx = CODIGOS.index(cod) + 1
    _, script, args, desc, principal = PASOS[idx - 1]
    cmd = f"python scripts\\paso.py {cod}" + (f"   (corre scripts\\{script} {' '.join(args)})" if not script.startswith("_") else "")
    print("=" * 80)
    print(f" CORRIDA {n} — PASO {idx}: {cod}")
    print(f" {desc}")
    print("=" * 80)
    antes = _snapshot()
    inicio = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    t0 = time.time()
    tabla_extra, mensaje = None, ""
    if script.startswith("_"):
        try:
            rc, mensaje, tabla_extra = globals()[script]()
        except Exception as e:  # noqa: BLE001
            rc, mensaje = 1, f"Error: {e}"
            print(mensaje)
        salida = [mensaje]
    else:
        env = {**os.environ, "PYTHONIOENCODING": "utf-8", "MPLBACKEND": "Agg"}
        p = subprocess.Popen([sys.executable, str(SCRIPTS / "_lanzar.py"), str(SCRIPTS / script), *args], cwd=str(ROOT),
                             stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                             encoding="utf-8", errors="replace", env=env)
        salida = []
        for linea in p.stdout:
            print(linea, end="")
            salida.append(linea.rstrip("\n"))
        rc = p.wait()
        if rc == 0 and cod == "T6":
            _copias_c7()
        if rc == 0 and cod == "P2":
            tabla_extra = _tabla_p2()
    dur = time.time() - t0

    if cod == "GS1" and rc == 2:
        estado = "No aplica"
        mensaje = "Se detuvo a propósito: el modelo vigente ya usa la hoja corregida GS_C (aplicada el 14-oct-2026)."
    elif rc == 0:
        estado = "Hecho"
        mensaje = mensaje or _resumen(cod) or "Terminó sin errores."
    else:
        estado = "Error"
        err = [s for s in salida if s.strip()][-1:] or ["(sin salida)"]
        mensaje = mensaje or f"Terminó con error: {err[0][:250]}"

    despues = _snapshot()
    ref = Path(cfg["referencia_abs"])
    archivos = []
    for r in sorted(k for k, v in despues.items() if antes.get(k) != v):
        filas = cols = ""
        df = _leer_tabla(ROOT / r) if r.endswith((".csv", ".xlsx")) else None
        if df is not None:
            filas, cols = len(df), df.shape[1]
        if (ref / r).exists() and r.endswith(".csv"):
            est, det = _comparar_csv(ref / r, ROOT / r)
        elif (ref / r).exists():
            est, det = "(no se compara)", "archivo Excel/imagen"
        else:
            est, det = "NUEVO", "no estaba en la referencia"
        if cod == "P1" and r.endswith("processed/ml_dataset_features.csv") and est == "CAMBIÓ":
            est, det = "NORMAL", "P1 lo deja sin IPM ni índice institucional; P2 se los agrega y lo vuelve a escribir."
        archivos.append({"archivo": r, "filas": filas, "cols": cols, "estado": est, "detalle": det})

    guardado = _registrar(n, cfg, idx, cod, desc, cmd, estado, inicio, dur, archivos, principal,
                          salida, tabla_extra, mensaje)
    print("\n" + "-" * 80)
    print(f" {cod}: {estado.upper()} en {dur:.1f} s — {mensaje}")
    cambios = [a for a in archivos if a["estado"] == "CAMBIÓ"]
    print(f" Archivos generados: {len(archivos)} | iguales a la referencia: "
          f"{sum(a['estado'] == 'IGUAL' for a in archivos)} | cambiaron: {len(cambios)}")
    print(f" Detalle en: {guardado.relative_to(ROOT)}  (hoja {idx:02d}_{cod})")
    if estado != "Error" and idx < len(PASOS):
        print(f" Siguiente:  python scripts\\paso.py {CODIGOS[idx]}")
    print("-" * 80)
    return 0 if estado != "Error" else 1


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("accion", help="iniciar | lista | todos | " + " | ".join(CODIGOS))
    ap.add_argument("numero", nargs="?", type=int, help="número de corrida (con 'iniciar')")
    ap.add_argument("--referencia", help="carpeta de respaldo contra la cual comparar (con 'iniciar')")
    ap.add_argument("--corrida", type=int, help="corrida a usar (por defecto, la más reciente)")
    a = ap.parse_args()
    if a.accion.lower() == "iniciar":
        if a.numero is None:
            sys.exit("Indique el número: python scripts\\paso.py iniciar 6")
        iniciar(a.numero, a.referencia)
        return 0
    n = a.corrida or _corrida_reciente()
    if a.accion.lower() == "lista":
        lista(n)
        return 0
    if a.accion.lower() == "todos":
        t0 = time.time()
        for cod in CODIGOS:
            if ejecutar(n, cod) != 0:
                print(f"\n>>> La corrida {n} se detuvo en {cod}. Corrija y continúe con: python scripts\\paso.py {cod}")
                return 1
        print(f"\n>>> CORRIDA {n} COMPLETA: {len(CODIGOS)} pasos en {(time.time() - t0) / 60:.1f} min. "
              f"Detalle en {_xlsx_path(n).relative_to(ROOT)}")
        return 0
    cod = a.accion.upper()
    if cod not in CODIGOS:
        sys.exit(f"Paso desconocido {a.accion}. Pasos: {', '.join(CODIGOS)}")
    return ejecutar(n, cod)


if __name__ == "__main__":
    raise SystemExit(main())
