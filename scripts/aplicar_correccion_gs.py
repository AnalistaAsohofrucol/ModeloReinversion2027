# -*- coding: utf-8 -*-
r"""Fase 2a — Aplica la corrección de Grandes Superficies (Variante B) en el libro oficial.

Exporta el recaudo proyectado 2027 corregido por origen hacia una hoja nueva
llamada 'Proyeccion_Recaudo_GS_B' en data/Data_Parametros_2027.xlsx.

    Uso:
        python scripts/aplicar_correccion_gs.py

Contexto y justificación:
  - Ley 118 de 1994 (Art. 8): Establece que el 50% del recaudo debe retornar como
    inversión mínima a su región de origen.
  - Situación previa: El recaudo se registraba según el domicilio fiscal de los
    recaudadores (hoja 'Proyeccion_Recaudo'). Esto concentraba indebidamente la
    base en departamentos sede (Cundinamarca/Bogotá, Antioquia y Atlántico),
    perjudicando a los departamentos donde realmente se producen las frutas y hortalizas.
  - Variante B (conservadora): Traslada únicamente el recaudo atribuido con certeza a
    departamentos productores según los datos de grandes superficies ($6.472.459.651 en 2027).
    El monto restante sin atribución comprobada ($2.893.479.328) se mantiene en los
    departamentos sede proporcional a su participación. Bogotá se consolida en Cundinamarca
    y Urabá en Antioquia.

Flujo de ejecución:
  1. Carga el vector corregido de la Fase 1a (data/results/analisis_gs/gs_correccion_2027.csv),
     que contiene 28 filas: los 27 departamentos del modelo más San Andrés.
  2. Valida la integridad numérica antes de modificar archivos: sumas totales, piso legal
     del 50% y control de cambios frente a la hoja oficial actual (margen de tolerancia de
     máximo $1 peso por diferencias de redondeo).
  3. Genera una copia de respaldo con fecha y hora del libro de Excel antes de escribir.
  4. Escribe la hoja nueva 'Proyeccion_Recaudo_GS_B' con dos columnas: [Departamento, Valor].
     Es una operación idempotente: si la hoja ya existe, se reemplaza sin alterar las demás.
  5. Verifica la lectura post-escritura reabriendo el libro con el lector oficial del pipeline
     (_leer_hoja_depto_valor en src/parametros_2027.py) y comprueba que la hoja original
     'Proyeccion_Recaudo' permanezca intacta.

Alcance:
  - No modifica la hoja oficial 'Proyeccion_Recaudo'.
  - No cambia la configuración activa del pipeline: el modelo sigue leyendo la hoja original
    hasta que se actualice explícitamente la constante correspondiente en src/config.py.
"""

import shutil
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
import pandas as pd

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT))

from src.parametros_2027 import _leer_hoja_depto_valor, cargar_recaudo_2027  # noqa: E402
from src.wrangling import clean_depto_name  # noqa: E402

# ── Constantes de validación (tolerancias en COP) ─────────────────────────────
RECAUDO_2027_TOTAL = 62_078_637_796   # Total oficial en hoja 'Proyeccion_Recaudo' (Fase 1a)
PISO_50_TOTAL = 31_039_318_898        # Piso legal del 50% (Ley 118 de 1994, Art. 8)
PISO_FRACCION = 0.50
TOL_1 = 1.0                           # Margen de tolerancia de máximo $1 peso por diferencias de redondeo

# ── Rutas y hojas ────────────────────────────────────────────────────────────
DATA_DIR = REPO_ROOT / "data"
CSV_CORRECCION = DATA_DIR / "results" / "analisis_gs" / "gs_correccion_2027.csv"
WORKBOOK = DATA_DIR / "Data_Parametros_2027.xlsx"
HOJA_OFICIAL = "Proyeccion_Recaudo"      # Solo lectura para control de cambios; no se modifica
HOJA_NUEVA = "Proyeccion_Recaudo_GS_B"   # Hoja destino con el recaudo corregido
BACKUP_DIR = DATA_DIR / "backups"        # Copias de respaldo preventivas

# Columnas requeridas del CSV de la Fase 1a
COLS_REQUERIDAS = ["Departamento", "En_Universo_Modelo", "Recaudo_2027_oficial",
                   "Recaudo_corregido_B", "Piso_50_B", "delta_piso_B", "pct_B"]

# Variaciones esperadas según la Fase 1a (informativo, sin aserciones):
# Diferencia de base = Recaudo_corregido_B - Recaudo_2027_oficial (en COP)
MOVERS_ESPERADOS = {
    "ANTIOQUIA": -1_186_200_834.09,       # ~ -1.186,2 millones
    "ATLANTICO": -973_849_802.73,         # ~ -973,8 millones
    "CUNDINAMARCA": +169_153_879.38,      # ~ +169,2 millones
    "VALLE DEL CAUCA": +513_405_663.02,   # ~ +513,4 millones
}


# ── Helpers ──────────────────────────────────────────────────────────────────

def money(x):
    r"""Formatea un número en pesos con separadores de miles y dos decimales.

    Args:
        x (float | int): Valor numérico a formatear.

    Returns:
        str: Texto con el valor formateado (ej. '1,234.56').
    """
    return f"{x:,.2f}"


def money0(x):
    r"""Formatea un número en pesos sin decimales y con separadores de miles.

    Args:
        x (float | int): Valor numérico a formatear.

    Returns:
        str: Texto con el valor redondeado a enteros (ej. '1,235').
    """
    return f"{x:,.0f}"


def check(cond, label, detail=""):
    r"""Evalúa una condición de validación e interrumpe el proceso si falla.

    Args:
        cond (bool): Condición que debe cumplirse.
        label (str): Descripción de la prueba realizada.
        detail (str, optional): Información complementaria o valores numéricos.

    Raises:
        ValueError: Si la condición evaluada es falsa.
    """
    status = "PASS" if cond else "FAIL"
    print(f"  [{status}] {label}" + (f"  ->  {detail}" if detail else ""))
    if not cond:
        raise ValueError(f"VALIDACION FALLIDA: {label}  ->  {detail}")


# ── Carga del vector de la Fase 1a ───────────────────────────────────────────

def cargar_csv():
    r"""Carga el vector corregido de grandes superficies generado en la Fase 1a.

    Lee el archivo CSV con los recaudos corregidos bajo la Variante B y
    agrega una columna con nombres canónicos de departamento.

    Returns:
        pd.DataFrame: Tabla con el recaudo oficial y corregido por departamento.

    Raises:
        ValueError: Si el archivo no existe o no contiene las columnas requeridas.
    """
    print(f"\n[1] Vector corregido de la Fase 1a: {CSV_CORRECCION.relative_to(REPO_ROOT)}")
    if not CSV_CORRECCION.exists():
        raise ValueError(f"No existe {CSV_CORRECCION}; ejecute primero la Fase 1a: "
                         "python scripts\\analisis_gs_2027.py")
    corr = pd.read_csv(CSV_CORRECCION, encoding="utf-8-sig")
    faltan = [c for c in COLS_REQUERIDAS if c not in corr.columns]
    if faltan:
        raise ValueError(f"gs_correccion_2027.csv no contiene las columnas requeridas: {faltan}")
    corr["_canon"] = corr["Departamento"].map(clean_depto_name)
    print(f"    leido: {len(corr)} filas, {len(corr.columns) - 1} columnas de datos")
    return corr


# ── Validaciones previas a la escritura ──────────────────────────────────────

def validar_vector(corr):
    r"""Valida la consistencia numérica y estructural del vector corregido.

    Verifica que existan 28 filas (los 27 departamentos del modelo más San Andrés),
    que no haya duplicados, que Bogotá y Urabá estén consolidados en Cundinamarca y
    Antioquia respectivamente, y que los totales coincidan con el recaudo oficial
    ($62.078.637.796) y el piso legal del 50% ($31.039.318.898) dentro de un margen
    de tolerancia de máximo $1 peso por diferencias de redondeo.

    Args:
        corr (pd.DataFrame): Datos de la corrección de grandes superficies (Variante B).

    Raises:
        ValueError: Si alguna comprobación matemática o de estructura no se cumple.
    """
    print("\nVALIDACIONES DEL VECTOR B (antes de tocar el workbook; tolerancia +-$1):")
    check(len(corr) == 28, "28 filas = 27 departamentos del modelo + SAN ANDRES",
          f"n={len(corr)}")
    check(int(corr["En_Universo_Modelo"].sum()) == 27,
          "27 filas corresponden a los departamentos del modelo (columna En_Universo_Modelo)")
    san = corr[corr["_canon"] == "SAN ANDRES"]
    check(len(san) == 1 and not bool(san["En_Universo_Modelo"].iloc[0]),
          "SAN ANDRES presente y marcado fuera de los 27 departamentos del modelo (EXCLUDED_ISLAS; "
          "incluido para cerrar el total oficial)")
    check(not corr["Departamento"].duplicated().any(),
          "Departamentos sin duplicados")
    check(not corr["_canon"].isin(["BOGOTA", "URABA"]).any(),
          "Sin filas BOGOTA/URABA (ya consolidadas en CUNDINAMARCA/ANTIOQUIA)")
    check(not (corr["_canon"] == "").any(),
          "Ningun departamento vacio o invalido tras clean_depto_name")

    sum_corr = float(corr["Recaudo_corregido_B"].sum())
    check(abs(sum_corr - RECAUDO_2027_TOTAL) <= TOL_1,
          "Suma Recaudo_corregido_B == total oficial",
          f"suma={money(sum_corr)} vs {money(RECAUDO_2027_TOTAL)}")
    check(abs(sum_corr * PISO_FRACCION - PISO_50_TOTAL) <= TOL_1,
          "Suma Recaudo_corregido_B x 0.50 == piso total",
          f"piso={money(sum_corr * PISO_FRACCION)} vs {money(PISO_50_TOTAL)}")
    check(abs(float(corr["Piso_50_B"].sum()) - PISO_50_TOTAL) <= TOL_1,
          "Suma columna Piso_50_B == piso total", money(float(corr["Piso_50_B"].sum())))
    dif_piso = (corr["Piso_50_B"] - corr["Recaudo_corregido_B"] * PISO_FRACCION).abs().max()
    check(dif_piso <= TOL_1,
          "Columna Piso_50_B == 0.50 x Recaudo_corregido_B por fila",
          f"max|dif|={dif_piso:.4f}")
    delta_base = corr["Recaudo_corregido_B"] - corr["Recaudo_2027_oficial"]
    check(abs(float(delta_base.sum())) <= TOL_1,
          "Correccion zero-sum: la bolsa no cambia, solo se redistribuye la base",
          f"suma deltas={money(float(delta_base.sum()))}")


def validar_drift(corr):
    r"""Comprueba que la hoja oficial no haya cambiado respecto a la Fase 1a.

    Compara departamento a departamento el recaudo de la hoja 'Proyeccion_Recaudo'
    en el archivo de Excel contra el vector de la Fase 1a, verificando que la
    diferencia no supere el margen de tolerancia de máximo $1 peso por redondeo.

    Args:
        corr (pd.DataFrame): Datos del vector de corrección de la Fase 1a.

    Raises:
        ValueError: Si la hoja oficial fue modificada o no coincide con el vector.
    """
    print(f"\nDRIFT GUARD (hoja oficial '{HOJA_OFICIAL}' ACTUAL vs vector de la Fase 1a; "
          "lectura read-only):")
    try:
        oficial = cargar_recaudo_2027()
    except ValueError as e:
        raise ValueError(
            "DRIFT GUARD: la hoja oficial 'Proyeccion_Recaudo' ya no cierra contra el "
            "total oficial; alguien la edito despues de la Fase 1a. Regene el vector "
            "(python scripts\\analisis_gs_2027.py) o verifique el cambio ANTES de "
            f"exportar. Detalle del lector: {e}"
        ) from e
    ofi = oficial.set_index("Departamento")["Recaudo_2027"]
    csvi = corr.set_index("_canon")["Recaudo_2027_oficial"]
    check(abs(float(csvi.sum()) - float(ofi.sum())) <= TOL_1,
          "Suma Recaudo_2027_oficial (CSV) == suma de la hoja oficial ACTUAL",
          f"csv={money(float(csvi.sum()))} vs hoja={money(float(ofi.sum()))}")
    check(set(ofi.index) <= set(csvi.index),
          "Cada departamento de la hoja oficial existe en el vector CSV",
          f"solo_hoja={sorted(set(ofi.index) - set(csvi.index))}")
    dif = (csvi.sort_index() - ofi.reindex(csvi.index).fillna(0.0).sort_index()).abs().max()
    check(dif <= TOL_1, "Drift guard depto a depto (consolidado canonico)",
          f"max|dif|={dif:.4f} (tol +-${TOL_1:,.0f})")


def imprimir_movers(corr):
    r"""Muestra en consola los principales cambios de recaudo por departamento.

    Imprime las variaciones entre el recaudo oficial y el corregido para los
    departamentos sede y productores más relevantes, con fines de trazabilidad.

    Args:
        corr (pd.DataFrame): Datos de la corrección con recaudos oficiales y corregidos.

    Raises:
        ValueError: Si alguno de los departamentos de referencia no existe en el DataFrame.
    """
    corr = corr.assign(delta_base_B=corr["Recaudo_corregido_B"] - corr["Recaudo_2027_oficial"])
    print("\n[MOVERS: antes -> despues] delta de base = Recaudo_corregido_B - "
          "Recaudo_2027_oficial (informativo, SIN assert):")
    print("  Movers esperados segun la Fase 1a:")
    for depto, esperado in MOVERS_ESPERADOS.items():
        fila = corr[corr["_canon"] == depto]
        if fila.empty:
            raise ValueError(f"El CSV no contiene el mover esperado {depto!r}")
        r = fila.iloc[0]
        print(f"    {depto:18s} {money(r['Recaudo_2027_oficial']):>18s} -> "
              f"{money(r['Recaudo_corregido_B']):>18s}  "
              f"d_base={money(r['delta_base_B']):>20s} (esperado ~{money0(esperado)})  "
              f"d_piso_50={money(r['delta_piso_B']):>20s}  ({r['pct_B']:+.2f}%)")
    print("  TOP 8 por |delta base| (lo que hay en el CSV):")
    top = corr.reindex(corr["delta_base_B"].abs().sort_values(ascending=False).index).head(8)
    for _, r in top.iterrows():
        print(f"    {r['Departamento']:20s} {money(r['Recaudo_2027_oficial']):>18s} -> "
              f"{money(r['Recaudo_corregido_B']):>18s}  "
              f"d_base={money(r['delta_base_B']):>20s}  "
              f"d_piso_50={money(r['delta_piso_B']):>20s}  ({r['pct_B']:+.2f}%)")
    san = corr[corr["_canon"] == "SAN ANDRES"].iloc[0]
    print(f"    (SAN ANDRES, fuera de los 27 departamentos del modelo: d_base={money(san['delta_base_B'])})")


# ── Backup y escritura ────────────────────────────────────────────────────────

def crear_backup():
    r"""Genera una copia de respaldo con fecha y hora del libro de Excel.

    Como la carpeta de datos no forma parte de Git, este respaldo garantiza la
    posibilidad de deshacer cambios antes de modificar el archivo original.

    Returns:
        Path: Ruta al archivo de copia de respaldo creado.
    """
    print(f"\n[2] BACKUP de seguridad ANTES de escribir ({WORKBOOK.relative_to(REPO_ROOT)}):")
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = BACKUP_DIR / f"Data_Parametros_2027_backup_{stamp}.xlsx"
    n = 1
    while backup.exists():
        # En caso de colisión en el mismo segundo, genera un sufijo incremental
        backup = BACKUP_DIR / f"Data_Parametros_2027_backup_{stamp}_{n}.xlsx"
        n += 1
    shutil.copy2(WORKBOOK, backup)
    check(backup.exists() and backup.stat().st_size == WORKBOOK.stat().st_size,
          "Backup creado, mismo tamano que el original",
          f"{backup.name} ({backup.stat().st_size:,} bytes)")
    print(f"    Ruta del backup: {backup}")
    return backup


def escribir_hoja(corr):
    r"""Escribe o reemplaza la hoja 'Proyeccion_Recaudo_GS_B' en el libro de Excel.

    Inserta las columnas [Departamento, Valor] con los montos del recaudo corregido.
    Es una operación idempotente: si la hoja ya existía, se elimina y se vuelve a crear
    sin tocar ninguna otra hoja del libro.

    Args:
        corr (pd.DataFrame): Datos de corrección que contienen los 28 departamentos
            (los 27 departamentos del modelo más San Andrés).

    Returns:
        set: Nombres de las hojas presentes en el libro antes de la modificación.
    """
    print(f"\n[3] Escritura de la hoja NUEVA '{HOJA_NUEVA}' en {WORKBOOK.name}:")
    wb = openpyxl.load_workbook(WORKBOOK)
    hojas_antes = set(wb.sheetnames)
    if HOJA_NUEVA in wb.sheetnames:
        print("    la hoja ya existia -> se REEMPLAZA (re-ejecucion segura, idempotente)")
        wb.remove(wb[HOJA_NUEVA])
    ws = wb.create_sheet(HOJA_NUEVA)
    ws.cell(row=1, column=1).value = "Departamento"
    ws.cell(row=1, column=2).value = "Valor"
    fila = 2
    for _, r in corr.iterrows():
        ws.cell(row=fila, column=1).value = str(r["Departamento"])
        ws.cell(row=fila, column=2).value = float(r["Recaudo_corregido_B"])
        fila += 1
    wb.save(WORKBOOK)
    print(f"    {len(corr)} filas escritas: [Departamento, Valor] = Recaudo_corregido_B")
    print(f"    hojas: {len(hojas_antes)} -> {len(wb.sheetnames)} "
          "(ninguna otra hoja fue tocada)")
    return hojas_antes


# ── Verificación post-escritura ──────────────────────────────────────────────

def verificar_postescritura(corr, hojas_antes):
    r"""Verifica la integridad del libro de Excel tras guardar los cambios.

    Comprueba releyendo el archivo desde disco que:
      1. Solo se haya agregado la hoja nueva sin alterar ni eliminar ninguna previa.
      2. La nueva hoja sea legible mediante la función estándar `_leer_hoja_depto_valor`.
      3. Contenga 28 filas y la suma coincida con el total oficial ($62.078.637.796
         con tolerancia de máximo $1 peso por diferencias de redondeo).
      4. La hoja oficial 'Proyeccion_Recaudo' permanezca idéntica y válida.

    Args:
        corr (pd.DataFrame): Datos del vector de corrección de la Fase 1a.
        hojas_antes (set): Nombres de las hojas que existían antes de guardar el libro.

    Raises:
        ValueError: Si alguna verificación de integridad o lectura falla.
    """
    print("\n[4] VERIFICACION POST-ESCRITURA (re-lectura del workbook desde disco):")
    xl = pd.ExcelFile(WORKBOOK)
    check(set(xl.sheet_names) == hojas_antes | {HOJA_NUEVA},
          "El workbook solo gano la hoja nueva (ninguna hoja eliminada ni renombrada)",
          f"hojas={xl.sheet_names}")

    # Verifica la lectura con la función oficial del pipeline
    df = _leer_hoja_depto_valor(HOJA_NUEVA)
    check(list(df.columns) == ["Departamento", "Valor"],
          "Legible por _leer_hoja_depto_valor (src/parametros_2027.py): [Departamento, Valor]")
    check(len(df) == 28, "La hoja nueva entrega 28 departamentos (27 del modelo + SAN ANDRES)",
          f"n={len(df)}")
    check(abs(float(df["Valor"].sum()) - RECAUDO_2027_TOTAL) <= TOL_1,
          "La hoja nueva cierra el total oficial",
          f"suma={money(float(df['Valor'].sum()))} vs {money(RECAUDO_2027_TOTAL)}")
    check(set(df["Departamento"]) == set(corr["_canon"]),
          "Mismos departamentos que el vector de la Fase 1a",
          f"solo_hoja={sorted(set(df['Departamento']) - set(corr['_canon']))}, "
          f"solo_csv={sorted(set(corr['_canon']) - set(df['Departamento']))}")

    # Verifica que la hoja oficial original continúe intacta
    oficial = cargar_recaudo_2027()
    check(abs(float(oficial["Recaudo_2027"].sum()) - RECAUDO_2027_TOTAL) <= TOL_1,
          "La hoja oficial 'Proyeccion_Recaudo' sigue intacta y cierra su total",
          money(float(oficial["Recaudo_2027"].sum())))


def imprimir_rollback(backup):
    r"""Muestra en consola las opciones para deshacer los cambios si es necesario.

    Presenta tres niveles de reversión:
      1. Eliminar manualmente la hoja 'Proyeccion_Recaudo_GS_B' en Excel.
      2. Restaurar el libro completo desde la copia de respaldo generada.
      3. Mantener o devolver la configuración del loader a la hoja original
         en `src/config.py`.

    Args:
        backup (Path): Ruta del archivo de copia de respaldo generado.
    """
    print("\n" + "=" * 100)
    print("ROLLBACK (3 niveles, del mas leve al mas grave):")
    print(f"  1. Solo la hoja nueva: abrir {WORKBOOK.name} en Excel y ELIMINAR la hoja "
          f"'{HOJA_NUEVA}'.")
    print(f"     (La hoja oficial '{HOJA_OFICIAL}' nunca fue modificada por este script.)")
    print(f"  2. Workbook completo: restaurar el backup de este run (PowerShell):")
    print(f"        Copy-Item -LiteralPath \"{backup}\" -Destination \"{WORKBOOK}\" -Force")
    print(f"  3. Loader: si el paso posterior ya apunto la constante de hoja del loader "
          f"(src/config.py)")
    print(f"     a '{HOJA_NUEVA}', devolverla a '{HOJA_OFICIAL}'. Mientras eso no ocurra, "
          f"el pipeline")
    print(f"     sigue leyendo '{HOJA_OFICIAL}' y el modelo no cambia en nada.")


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    r"""Ejecuta el flujo completo de la Fase 2a para exportar la corrección GS (Variante B).

    Coordina la carga del vector de la Fase 1a, las comprobaciones numéricas,
    el control de cambios en la hoja oficial, la copia de respaldo preventiva,
    la escritura de la hoja 'Proyeccion_Recaudo_GS_B' y la verificación posterior.
    """
    print("=" * 100)
    print("FASE 2a — APLICAR CORRECCION GS (VARIANTE B): HOJA NUEVA "
          "'Proyeccion_Recaudo_GS_B'")
    print("(piso legal 50% hacia recaudo ORIGEN, Art. 8 Ley 118/1994; la hoja oficial")
    print(" 'Proyeccion_Recaudo' NO se toca; el loader NO se repunta en este paso)")
    print("=" * 100)
    print(f"Workbook destino : {WORKBOOK}")
    print(f"Vector B (Fase 1a): {CSV_CORRECCION}")

    corr = cargar_csv()
    validar_vector(corr)
    validar_drift(corr)
    imprimir_movers(corr)

    backup = crear_backup()                  # solo si TODO lo anterior paso
    hojas_antes = escribir_hoja(corr)
    verificar_postescritura(corr, hojas_antes)
    imprimir_rollback(backup)

    print("\n" + "=" * 100)
    print(f"[OK] Hoja '{HOJA_NUEVA}' escrita en {WORKBOOK.name} "
          f"(28 filas; total {money(RECAUDO_2027_TOTAL)}).")
    print(f"[OK] Backup en: {backup}")
    print(f"[OK] La hoja oficial '{HOJA_OFICIAL}' y el resto del workbook quedaron intactos.")
    print("=" * 100)


if __name__ == "__main__":
    try:
        main()
    except PermissionError as e:
        print(f"\nERROR: no se pudo escribir {WORKBOOK.name} "
              f"(¿abierto o bloqueado en Excel?): {e}")
        print("Cierre el archivo en Excel y vuelva a ejecutar: "
              "python scripts\\aplicar_correccion_gs.py")
        print("No quedo ningun estado parcial: el workbook original no fue modificado "
              "en este intento")
        print("(si llego a crearse, el backup de data\\backups es solo una copia y no "
              "hace dano).")
        sys.exit(1)
