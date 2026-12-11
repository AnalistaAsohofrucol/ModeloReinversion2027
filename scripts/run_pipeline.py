#!/usr/bin/env python
r"""
Orquestador principal del pipeline de reinversión ASOHOFRUCOL 2027 (etapas T1 a T6).

Ejecuta en orden secuencial y estricto los 6 scripts del replanteo como
subprocesos independientes. Cada script lee del disco las salidas del anterior
y escribe las suyas. Permite configurar escenarios de equidad (C4, C7 o base
S1); la modalidad de proyectos productivos 2027 es UNICA (completos). Este
orquestador NO ejecuta el pipeline legacy (wrangling/stacking/rf/ridge viejo)
ni escribe formatos viejos (Stacking_Suave/RF_Suave).

Para una explicación detallada del flujo, supuestos y validación de
entregables, consulte la documentación en docs/proceso_completo_pipeline.md.

Los scripts T1-T3 usan rutas relativas al repositorio, por lo que todos se
lanzan con cwd = raiz del repositorio, calculada desde este archivo (no
depende del directorio desde donde se invoca el orquestador).

Etapas del pipeline:
    T1  scripts/preparar_dataset_share.py    -> data/processed/dataset_share.csv
    T2  scripts/modelo_ridge_share.py        -> data/results/evidencia/t2_*
    T3  scripts/modelo_rf_share.py           -> data/results/evidencia/t3_*
    T4  scripts/contraste_share_vs_indice.py -> data/results/evidencia/t4_*
    T5  scripts/aplicar_restricciones.py     -> data/results/evidencia/t5_*
    T6  scripts/generar_entregable_final.py  -> data/results/05_*, 07_*, evidencia/t6_*

Uso:
    python scripts/run_pipeline.py
    python scripts/run_pipeline.py --escenario C7

Modalidad de proyectos productivos 2027: UNICA (completos — todos los
proyectos de la hoja Proyectos_2027). La modalidad 'seleccionados' fue
eliminada el 2026-11-03 (decision de depuracion).
"""

import argparse
import shutil
import subprocess
import sys
from pathlib import Path

# Raíz del repositorio (scripts/ -> raíz), independiente del cwd de invocación.
ROOT = Path(__file__).resolve().parents[1]
SCRIPTS_DIR = ROOT / "scripts"

# Secuencia oficial de ejecución: cada tarea requiere los datos procesados en la anterior.
TAREAS = [
    ("T1", "preparar_dataset_share.py", "Dataset de share (target_share + outliers)"),
    ("T2", "modelo_ridge_share.py", "Ridge LOOCV sobre log-share"),
    ("T3", "modelo_rf_share.py", "Random Forest LOOCV sobre log-share"),
    ("T4", "contraste_share_vs_indice.py", "Contraste modelos vs indice legacy"),
    ("T5", "aplicar_restricciones.py", "Cascada 2027: Fito -> Proyectos -> PNFH (piso+equidad+fomento) -> Otros"),
    ("T6", "generar_entregable_final.py", "Entregable final 05/07 (autoritativo)"),
]

# Entregables obligatorios que deben existir al finalizar la etapa T6.
ENTREGABLES = [
    ROOT / "data" / "results" / "05_asignacion_final.csv",
    ROOT / "data" / "results" / "05_asignacion_final.xlsx",
    ROOT / "data" / "results" / "07_validacion_modelo.xlsx",
    ROOT / "data" / "results" / "07_validacion_modelo.csv",
    ROOT / "data" / "results" / "evidencia" / "t6_antes_vs_despues.csv",
]

# Tablas de evidencia intermedia a versionar con el sufijo del escenario.
EVIDENCIA_INTERMEDIA = [
    "t1_outliers_por_depto.csv",
    "t1_distribucion_antes_despues.csv",
    "t2_loocv_ridge_por_depto.csv",
    "t2_metricas_ridge.csv",
    "t2_coeficientes_ridge.csv",
    "t2_evidencia_choco.csv",
    "t3_loocv_rf_por_depto.csv",
    "t3_metricas_rf.csv",
    "t3_importancia_permutacion.csv",
    "t3_consistencia_ridge_rf.csv",
    "t3_correlaciones.csv",
    "t3_evidencia_choco.csv",
    "t4_comparacion_por_depto.csv",
    "t4_metricas_contraste.csv",
    "t4_peso_indice.csv",
    "t4_casos_bandera.csv",
    "t5_asignacion_final_modelo.csv",
    "t5_metricas_restricciones.csv",
    "t5_casos_clave.csv",
    "t6_antes_vs_despues.csv",
]


def ejecutar_tarea(etiqueta: str, script: str, descripcion: str, escenario: str | None = None) -> None:
    """Ejecuta un script del pipeline como subproceso independiente.

    Lanza el script en un proceso hijo configurando el directorio de trabajo
    en la raíz del repositorio, pasando el argumento de escenario a la etapa
    que lo requiere (T1).

    Args:
        etiqueta: Identificador de la etapa del pipeline (ej. "T1", "T5").
        script: Nombre del archivo de script dentro del directorio `scripts/`.
        descripcion: Texto descriptivo de la tarea para mostrar en consola.
        escenario: Código de escenario opcional ("C4", "C7") para T1.

    Raises:
        subprocess.CalledProcessError: Si el subproceso finaliza con código de error diferente de cero.
        FileNotFoundError: Si no se encuentra el archivo del script en disco.
    """
    ruta = SCRIPTS_DIR / script
    print("\n" + "=" * 60)
    print(f" {etiqueta}: {descripcion}")
    print(f" Script: scripts/{script}")
    if escenario:
        print(f" Escenario: {escenario}")
    print("=" * 60)

    cmd = [sys.executable, str(ruta)]
    if escenario and etiqueta == "T1":
        dataset_path = ROOT / "data" / "processed" / f"ml_dataset_features_{escenario}.csv"
        cmd.extend(["--dataset", str(dataset_path)])

    subprocess.run(cmd, check=True, cwd=str(ROOT))

    print(f"\n[OK] {etiqueta}: {script} finalizado correctamente")


def renombrar_evidencia(escenario: str) -> None:
    """Copia entregables y tablas de evidencia intermedias agregando el sufijo del escenario.

    Crea réplicas de los archivos generados durante la corrida incorporando el identificador
    del escenario (ej. '_C7') en su nombre para evitar sobreescrituras y facilitar comparaciones.

    Args:
        escenario: Identificador del escenario ejecutado (por ejemplo, "C4" o "C7").
    """
    evidencia_dir = ROOT / "data" / "results" / "evidencia"
    resultados_dir = ROOT / "data" / "results"

    print(f"\n[INFO] Guardando resultados con sufijo _{escenario}...")

    # Copia entregables consolidados
    for ruta in ENTREGABLES:
        if ruta.exists():
            destino = ruta.parent / (ruta.stem + f"_{escenario}" + ruta.suffix)
            shutil.copy2(ruta, destino)
            print(f"  [COPY] {ruta.name} -> {destino.name}")

    # Copia reportes de evidencia intermedia
    for nombre in EVIDENCIA_INTERMEDIA:
        origen = evidencia_dir / nombre
        if origen.exists():
            destino = evidencia_dir / (origen.stem + f"_{escenario}" + origen.suffix)
            shutil.copy2(origen, destino)

    # Copia el dataset procesado de participación
    ds_share = ROOT / "data" / "processed" / "dataset_share.csv"
    if ds_share.exists():
        destino = ROOT / "data" / "processed" / f"dataset_share_{escenario}.csv"
        shutil.copy2(ds_share, destino)
        print(f"  [COPY] dataset_share.csv -> dataset_share_{escenario}.csv")


def resumen_final() -> int:
    """Verifica la existencia física de los entregables esperados en disco e imprime un balance.

    Revisa si cada uno de los archivos en `ENTREGABLES` fue generado exitosamente
    por la etapa final del pipeline.

    Returns:
        int: Cantidad de archivos entregables faltantes (0 si la verificación es exitosa).
    """
    print("\n" + "=" * 60)
    print(" RESUMEN DE ENTREGABLES ")
    print("=" * 60)

    faltantes = 0
    for ruta in ENTREGABLES:
        if ruta.exists():
            print(f"  [OK] {ruta.relative_to(ROOT)}")
        else:
            print(f"  [MISSING] {ruta.relative_to(ROOT)}")
            faltantes += 1
    return faltantes


def main() -> int:
    """Punto de entrada que coordina la ejecución secuencial de T1 a T6.

    Parsea los argumentos de línea de comandos, orquesta la corrida de cada script
    en orden estricto deteniendo el proceso ante cualquier falla, copia la evidencia
    por escenario si aplica y comprueba la integridad de los entregables finales.

    Returns:
        int: 0 si la ejecución y validación de entregables fue exitosa; 1 si ocurrió algún error.
    """
    parser = argparse.ArgumentParser(
        description="Pipeline T1-T6 del modelo de reinversion ASOHOFRUCOL"
    )
    parser.add_argument(
        "--escenario",
        type=str,
        default=None,
        choices=["C4", "C7"],
        help="Escenario de indice de equidad (C4 o C7). Si no se especifica, usa S1.",
    )
    args = parser.parse_args()

    escenario = args.escenario

    print("=" * 60)
    print(" PIPELINE OFICIAL T1-T6 — MODELO DE REINVERSION ASOHOFRUCOL 2027 ")
    if escenario:
        print(f" ESCENARIO: {escenario}")
    else:
        print(" ESCENARIO: S1 (default)")
    print(" PROYECTOS: completos (modalidad unica)")
    print("=" * 60)

    for etiqueta, script, descripcion in TAREAS:
        try:
            ejecutar_tarea(etiqueta, script, descripcion, escenario=escenario)
        except subprocess.CalledProcessError:
            print(f"\n[FAIL] {etiqueta}: {script} termino con error.")
            print("El pipeline se detuvo; corrija el error y reintente.")
            return 1
        except FileNotFoundError:
            print(f"\n[FAIL] {etiqueta}: no se encontro el script {script}.")
            print("El pipeline se detuvo; corrija el error y reintente.")
            return 1

    if escenario:
        renombrar_evidencia(escenario)

    faltantes = resumen_final()

    print("\n" + "=" * 60)
    if faltantes == 0:
        print(" PIPELINE T1-T6 COMPLETADO CON EXITO ")
    else:
        print(f" PIPELINE T1-T6 COMPLETADO CON {faltantes} ENTREGABLE(S) FALTANTE(S) ")
    print("=" * 60)

    return 0 if faltantes == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
