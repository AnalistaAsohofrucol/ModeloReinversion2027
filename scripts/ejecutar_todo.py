#!/usr/bin/env python
r"""
Corrida completa del Modelo de Reinversión 2027 con un solo comando.

Qué hace, en orden:
  0. Respalda data/processed, data/results y results en data/backups/corrida_<sello>/
  1. Ejecuta los pasos del modelo (P0 -> Q3), deteniéndose ante el primer error.
  2. Compara cada CSV nuevo contra el respaldo y escribe
     results/comparacion_corridas/comparacion_<sello>.xlsx
     (hoja Resumen: IGUAL/CAMBIÓ por archivo; hoja Asignacion_C7: cambio por departamento).
  3. Deja el log completo en _logs/corrida_<sello>.log

Uso:
    python scripts/ejecutar_todo.py            # corrida completa (recomendada)
    python scripts/ejecutar_todo.py --sin-p0   # no recalcula la proyección de origen 2027
    python scripts/ejecutar_todo.py --solo-comparar data/backups/corrida_XXXX

No ejecuta los pre-pasos GS (aplicar_correccion_gs*.py): escriben en los libros de
parámetros y solo se corren a mano al reconstruir la base del recaudo GS.
"""
from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
SELLO = datetime.now().strftime("%Y%m%d_%H%M%S")
LOG_DIR = ROOT / "_logs"
BACKUP_DIR = ROOT / "data" / "backups" / f"corrida_{SELLO}"
CARPETAS_RESPALDO = ["data/processed", "data/results", "results"]
EXCLUIR_RESPALDO = {"backups", "comparacion_corridas"}

# (código, script o función interna, argumentos, descripción)
PASOS = [
    ("GV", "excluir_recaudo_sin_alcance.py", [], "Saca a Guaviare del recaudo 2027 (reparte su recaudo SIPSA)"),
    ("CEA", "incorporar_recaudador_cea.py", [], "Suma el recaudador CEA (Atlántico, mango) y lo lleva al origen"),
    ("DOM", "generar_domicilio_oficial.py", [], "Domicilio 2027 del modelo desde la hoja oficial ($62.079M)"),
    ("P0", "proyectar_origen_2027.py", ["--skip-plots"], "Proyección OLS del recaudo en origen 2027"),
    ("P1", "regenerate_ml_dataset.py", [], "Dataset base de 26 departamentos desde fuentes"),
    ("P2", "generar_datasets_escenarios.py", [], "IPM + Desempeño institucional e Índice de Equidad S1/C4/C7"),
    ("T1-T6", "run_pipeline.py", ["--escenario", "C7"], "Pipeline oficial: share, Ridge, RF, contraste, cascada, entregable"),
    ("Q1", "contraste_2026.py", [], "Contraste contra la inversión real 2026"),
    ("E0", "_exportar_dataset_share_xlsx", [], "Exporta results/dataset_share_C7.xlsx desde el CSV oficial"),
    ("E1", "generar_desglose_indice_equidad.py", [], "Desglose del Índice de Equidad C7"),
    ("E2", "generar_desglose_asignacion.py", [], "Desglose de la asignación final"),
    ("E3", "generar_comparativo_2027_vs_2026.py", [], "Comparativo 2027 vs 2026"),
    ("E4", "generar_comparativo_asignacion.py", [], "Comparativo de asignación 2027 vs 2026 (3 hojas)"),
    ("E5", "generar_recaudo_gs_antes_despues.py", [], "Recaudo Grandes Superficies antes/después"),
    ("E6", "generar_evidencia_organizada.py", [], "Paquetes de evidencia núcleo y soporte"),
    ("E7", "generar_tabla_inversion_departamental.py", [], "Tabla de inversión departamental 2027 (presentación)"),
    ("PN", "suavizar_plan_nacional.py", [], "Plan Nacional ajustado: sin pendientes negativos (porcentajes de E8)"),
    ("E8", "generar_tabla_proyectos_formulados.py", [], "Proyección 2027 frente a proyectos formulados (presentación)"),
    ("Q2", "verify_results.py", [], "Verificación de archivos y sumas"),
    ("Q3", "run_tests.py", [], "Pruebas automáticas (invariantes legales y de datos)"),
]


class Log:
    def __init__(self, ruta: Path):
        ruta.parent.mkdir(parents=True, exist_ok=True)
        self.f = open(ruta, "w", encoding="utf-8")

    def __call__(self, msg: str = "") -> None:
        print(msg, flush=True)
        self.f.write(msg + "\n")
        self.f.flush()


def respaldar(log: Log) -> None:
    for rel in CARPETAS_RESPALDO:
        origen = ROOT / rel
        if not origen.exists():
            continue
        destino = BACKUP_DIR / rel
        shutil.copytree(origen, destino, ignore=lambda d, n: [x for x in n if x in EXCLUIR_RESPALDO or x.startswith("backup_")])
    log(f"[RESPALDO] {BACKUP_DIR.relative_to(ROOT)}")


def _exportar_dataset_share_xlsx(log: Log) -> None:
    ds = pd.read_csv(ROOT / "data" / "processed" / "dataset_share_C7.csv")
    ds.to_excel(ROOT / "results" / "dataset_share_C7.xlsx", index=False)
    log("  results/dataset_share_C7.xlsx actualizado desde data/processed/dataset_share_C7.csv")


def ejecutar(log: Log, codigo: str, script: str, args: list[str], desc: str) -> bool:
    log("\n" + "=" * 70)
    log(f" {codigo}: {desc}")
    log("=" * 70)
    t0 = time.time()
    if script.startswith("_"):
        try:
            globals()[script](log)
            ok = True
        except Exception as e:  # noqa: BLE001
            log(f"  ERROR: {e}")
            ok = False
    else:
        env = {**__import__("os").environ, "PYTHONIOENCODING": "utf-8", "MPLBACKEND": "Agg"}
        p = subprocess.run([sys.executable, str(ROOT / "scripts" / "_lanzar.py"), str(ROOT / "scripts" / script), *args], cwd=str(ROOT),
                           capture_output=True, text=True, encoding="utf-8", errors="replace", env=env)
        for linea in (p.stdout + p.stderr).splitlines():
            log.f.write("    " + linea + "\n")
        ok = p.returncode == 0
        if not ok:
            log("  --- últimas líneas ---")
            for linea in (p.stdout + p.stderr).splitlines()[-25:]:
                log("    " + linea)
    log(f"  [{'OK' if ok else 'FALLÓ'}] {codigo} en {time.time() - t0:.1f} s")
    return ok


def _comparar_df(a: pd.DataFrame, b: pd.DataFrame) -> tuple[str, str, float]:
    if a.shape[0] != b.shape[0]:
        return "CAMBIÓ", f"filas {a.shape[0]} -> {b.shape[0]}", np.nan
    cols, difmax = [], 0.0
    for c in [c for c in a.columns if c in b.columns]:
        x, y = a[c], b[c]
        if pd.api.types.is_numeric_dtype(x) and pd.api.types.is_numeric_dtype(y):
            d = np.abs(x.to_numpy(float) - y.to_numpy(float))
            d = np.nanmax(d) if np.isfinite(d).any() else 0.0
            esc = max(1.0, np.nanmax(np.abs(x.to_numpy(float))) if len(x) else 1.0)
            if d > 1e-6 * esc or (x.isna() != y.isna()).any():
                cols.append(c)
                difmax = max(difmax, float(d))
        elif not (x.astype(object).fillna("").astype(str).to_numpy()
                  == y.astype(object).fillna("").astype(str).to_numpy()).all():
            cols.append(c + " (texto)")
    nuevas = sorted(set(b.columns) - set(a.columns))
    quitadas = sorted(set(a.columns) - set(b.columns))
    det = []
    if cols:
        det.append("cambian: " + ", ".join(cols[:12]) + (" ..." if len(cols) > 12 else ""))
    if nuevas:
        det.append("columnas nuevas: " + ", ".join(nuevas))
    if quitadas:
        det.append("columnas quitadas: " + ", ".join(quitadas))
    return ("IGUAL" if not det else "CAMBIÓ"), "; ".join(det), difmax


def comparar(log: Log, respaldo: Path) -> Path:
    filas = []
    for rel in CARPETAS_RESPALDO:
        nuevo_dir, viejo_dir = ROOT / rel, respaldo / rel
        rutas = {p.relative_to(ROOT).as_posix() for p in nuevo_dir.rglob("*.csv")}
        rutas |= {p.relative_to(respaldo).as_posix() for p in viejo_dir.rglob("*.csv")} if viejo_dir.exists() else set()
        for r in sorted(rutas):
            if any(x in r for x in ("/backups/", "/backup_", "comparacion_corridas")):
                continue
            n, v = ROOT / r, respaldo / r
            if not v.exists():
                filas.append((r, "NUEVO", "", np.nan)); continue
            if not n.exists():
                filas.append((r, "YA NO EXISTE", "", np.nan)); continue
            try:
                est, det, dm = _comparar_df(pd.read_csv(v), pd.read_csv(n))
            except Exception as e:  # noqa: BLE001
                est, det, dm = "NO SE PUDO LEER", str(e), np.nan
            filas.append((r, est, det, dm))
    resumen = pd.DataFrame(filas, columns=["Archivo", "Estado", "Detalle", "Diferencia_maxima"])

    hojas = {"Resumen": resumen}
    f05 = "data/results/05_asignacion_final_C7.csv"
    if (respaldo / f05).exists() and (ROOT / f05).exists():
        cols = ["Fitosanitario", "Proyectos", "PNFH", "Otros", "Total_Recibido", "Piso_Legal_50"]
        a = pd.read_csv(respaldo / f05).set_index("Departamento")
        b = pd.read_csv(ROOT / f05).set_index("Departamento")
        det = pd.DataFrame(index=sorted(set(a.index) | set(b.index)))
        det.index.name = "Departamento"
        for c in [c for c in cols if c in a.columns and c in b.columns]:
            det[f"{c}_antes"] = a[c]
            det[f"{c}_ahora"] = b[c]
            det[f"{c}_diferencia"] = b[c] - a[c]
        if "Total_Recibido_antes" in det:
            det["Total_variacion_%"] = np.where(det["Total_Recibido_antes"] != 0,
                                                det["Total_Recibido_diferencia"] / det["Total_Recibido_antes"] * 100, np.nan)
        det.loc["TOTAL"] = det.sum(numeric_only=True)
        det.loc["TOTAL", "Total_variacion_%"] = np.nan
        hojas["Asignacion_C7"] = det.reset_index()

    salida = ROOT / "results" / "comparacion_corridas" / f"comparacion_{SELLO}.xlsx"
    salida.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(salida, engine="openpyxl") as w:
        for nombre, df in hojas.items():
            df.to_excel(w, sheet_name=nombre, index=False)
            ws = w.sheets[nombre]
            for i, col in enumerate(df.columns, 1):
                ws.column_dimensions[ws.cell(1, i).column_letter].width = min(60, max(12, len(str(col)) + 2))
            ws.freeze_panes = "B2"

    cuenta = resumen["Estado"].value_counts().to_dict()
    log("\n" + "=" * 70)
    log(" COMPARACIÓN CONTRA LA CORRIDA ANTERIOR")
    log("=" * 70)
    log("  " + ", ".join(f"{k}: {v}" for k, v in cuenta.items()))
    for _, r in resumen[resumen["Estado"] != "IGUAL"].head(30).iterrows():
        log(f"  [{r.Estado}] {r.Archivo}  {r.Detalle[:120]}")
    if "Asignacion_C7" in hojas:
        t = hojas["Asignacion_C7"].set_index("Departamento")
        if "Total_Recibido_diferencia" in t:
            cambio = t.drop("TOTAL")["Total_Recibido_diferencia"].abs().max()
            log(f"  Mayor cambio en Total_Recibido por departamento: ${cambio:,.0f}")
    log(f"  Detalle: {salida.relative_to(ROOT)}")
    return salida


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--sin-p0", action="store_true", help="No recalcular la proyección de origen 2027")
    ap.add_argument("--solo-comparar", metavar="RESPALDO", help="Solo compara el estado actual contra un respaldo")
    ap.add_argument("--solo-e0", action="store_true", help="Solo exporta results/dataset_share_C7.xlsx (paso E0)")
    args = ap.parse_args()

    if args.solo_e0:
        _exportar_dataset_share_xlsx(print)
        return 0

    log = Log(LOG_DIR / f"corrida_{SELLO}.log")
    log(f"MODELO DE REINVERSIÓN 2027 — corrida {SELLO}")
    log(f"Python: {sys.executable} ({sys.version.split()[0]})")

    if args.solo_comparar:
        comparar(log, (ROOT / args.solo_comparar).resolve())
        return 0

    respaldar(log)
    pasos = [p for p in PASOS if not (args.sin_p0 and p[0] == "P0")]
    t0 = time.time()
    for codigo, script, a, desc in pasos:
        if not ejecutar(log, codigo, script, a, desc):
            log(f"\nLa corrida se detuvo en {codigo}. Sus resultados anteriores siguen en {BACKUP_DIR.relative_to(ROOT)}.")
            try:
                comparar(log, BACKUP_DIR)
            except Exception:  # noqa: BLE001
                pass
            return 1
    comparar(log, BACKUP_DIR)
    log(f"\nCORRIDA COMPLETA en {(time.time() - t0) / 60:.1f} min. Log: _logs/corrida_{SELLO}.log")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
