# -*- coding: utf-8 -*-
r"""Fase 3b — Aplicación de la corrección Variante C al archivo oficial de parámetros.

Exporta el vector corregido de recaudo para Grandes Superficies (GS) según la
Variante C a una hoja nueva llamada 'Proyeccion_Recaudo_GS_C' dentro de
data/Data_Parametros_2027.xlsx.

Contexto y justificación metodológica:
    - La Ley 118 de 1994 (Art. 8) exige destinar al menos el 50% del recaudo
      al departamento de origen de la producción agrícola.
    - La Variante B asignó el origen directo reportado por las cadenas de retail,
      pero acumuló todo el recaudo atribuido a Bogotá en Cundinamarca por regla
      territorial.
    - La Variante C toma esa bolsa de Bogotá ($2.836.117.512,07 COP) y la
      redistribuye entre los departamentos que realmente abastecen a la capital,
      utilizando participaciones de volumen físico del SIPSA (DANE) para frutas,
      hortalizas y otros grupos (ventana 2024-2025).
    - Es un ajuste de suma cero: el total nacional no cambia, solo se redistribuye
      la base de cálculo entre los 27 departamentos del modelo.
    - Para la formulación matemática detallada y soporte técnico, consultar:
      docs/scripts/metodologia_variante_c_gs_sipsa.md.

Flujo del script:
    1. Carga el vector validado en Fase 3a (gs_correccion_2027_GS_C.csv; 28 filas:
       los 27 departamentos del modelo más San Andrés).
    2. Ejecuta validaciones estrictas antes de modificar el archivo (control de
       suma cero, anclas en Antioquia/Cundinamarca y control de cambios frente a
       las hojas existentes con tolerancia de máximo $1 peso por redondeo).
    3. Genera una copia de seguridad con fecha y hora en data/backups/.
    4. Escribe o reemplaza de forma segura la hoja 'Proyeccion_Recaudo_GS_C'.
    5. Relee el archivo para asegurar paridad numérica y verificar que las
       hojas previas no sufrieron alteraciones.

Uso:
    python scripts/aplicar_correccion_gs_c.py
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

from src.parametros_2027 import _leer_hoja_depto_valor  # noqa: E402
from src.wrangling import clean_depto_name  # noqa: E402

# ── Constantes de validacion (tolerancias en COP) ─────────────────────────────
RECAUDO_2027_TOTAL = 62_078_637_796   # Total oficial de la hoja 'Proyeccion_Recaudo'
PISO_50_TOTAL = 31_039_318_898        # 50% del recaudo total (piso legal, Art. 8 Ley 118/1994)
PISO_FRACCION = 0.50
TOL_1 = 1.0                           # Tolerancia de máximo $1 peso por redondeo

# ── Rutas y hojas ────────────────────────────────────────────────────────────
DATA_DIR = REPO_ROOT / "data"
CSV_CORRECCION = DATA_DIR / "results" / "analisis_gs" / "gs_correccion_2027_GS_C.csv"
WORKBOOK = DATA_DIR / "Data_Parametros_2027.xlsx"
HOJA_OFICIAL = "Proyeccion_Recaudo"           # Solo lectura (control de cambios); no se modifica
HOJA_BASE_ACTUAL = "Proyeccion_Recaudo_GS_B"  # Solo lectura (base activa B en producción)
HOJA_NUEVA = "Proyeccion_Recaudo_GS_C"        # Hoja de destino para el vector corregido C
BACKUP_DIR = DATA_DIR / "backups"             # Carpeta de copias de seguridad de respaldo

# Columnas requeridas del CSV de la Fase 3a
COLS_REQUERIDAS = ["Departamento", "En_Universo_Modelo", "Recaudo_2027_oficial",
                   "Recaudo_corregido_B", "Recaudo_corregido_C",
                   "Piso_50_C", "delta_piso_C", "pct_C"]

# Recaudo atribuido a Bogotá redistribuido en la Variante C (en COP).
BOGOTA_ORIGEN_2027 = 2_836_117_512.07   # Frutas: $1.702,4M / Hortalizas: $1.060,3M / Otros: $73,4M

# Valores de referencia de la Fase 3a para los dos departamentos principales:
# tupla (Recaudo_corregido_C, Piso_50_C) en COP.
ANCLAS_3A = {
    "ANTIOQUIA": (15_781_473_450.88, 7_890_736_725.44),
    "CUNDINAMARCA": (15_944_040_748.38, 7_972_020_374.19),
}

# Variaciones de base esperadas frente a la Variante B (informativo, sin assert):
# Recaudo_corregido_C - Recaudo_corregido_B, en COP.
MOVERS_ESPERADOS = {
    "CUNDINAMARCA": -1_956_505_613.04,   # Cede el recaudo atribuido a Bogotá
    "BOYACA": +569_180_379.74,
    "META": +547_839_908.85,
    "TOLIMA": +155_929_886.12,
    "SANTANDER": +144_085_427.37,
    "HUILA": +122_015_564.58,
    "ANTIOQUIA": +40_993_854.27,          # Participación SIPSA en frutas del abastecimiento a Bogotá
}


# ── Helpers ──────────────────────────────────────────────────────────────────

def money(x):
    """Formatea un número como cifra monetaria con separador de miles y dos decimales.

    Args:
        x (float | int): Valor monetario en pesos colombianos (COP).

    Returns:
        str: Cadena formateada (ej. '1,500,000.00').
    """
    return f"{x:,.2f}"


def money0(x):
    """Formatea un número como cifra monetaria entera con separador de miles.

    Args:
        x (float | int): Valor monetario en pesos colombianos (COP).

    Returns:
        str: Cadena formateada sin decimales (ej. '1,500,000').
    """
    return f"{x:,.0f}"


def check(cond, label, detail=""):
    """Evalúa una condición crítica y detiene el proceso si no se cumple.

    Args:
        cond (bool): Condición lógica a verificar.
        label (str): Mensaje descriptivo de la validación.
        detail (str, optional): Información adicional o cifras observadas.

    Raises:
        ValueError: Si la condición es falsa, interrumpiendo el flujo.
    """
    status = "PASS" if cond else "FAIL"
    print(f"  [{status}] {label}" + (f"  ->  {detail}" if detail else ""))
    if not cond:
        raise ValueError(f"VALIDACION FALLIDA: {label}  ->  {detail}")


# ── Carga del vector de la Fase 3a ───────────────────────────────────────────

def cargar_csv():
    """Lee y valida las columnas del vector corregido de la Variante C.

    Verifica que exista el archivo generado en la Fase 3a
    (gs_correccion_2027_GS_C.csv), que contenga las columnas obligatorias y
    estandariza los nombres de departamento según las reglas del proyecto.

    Returns:
        pd.DataFrame: Tabla con el recaudo corregido para los 27 departamentos
        del modelo más San Andrés.

    Raises:
        ValueError: Si no se encuentra el archivo CSV o faltan columnas esperadas.
    """
    print(f"\n[1] Vector corregido C de la Fase 3a: {CSV_CORRECCION.relative_to(REPO_ROOT)}")
    if not CSV_CORRECCION.exists():
        raise ValueError(f"No existe {CSV_CORRECCION}; ejecute primero la Fase 3a: "
                         "python scripts\\analisis_gs_sipsa_2027.py")
    corr = pd.read_csv(CSV_CORRECCION, encoding="utf-8-sig")
    faltan = [c for c in COLS_REQUERIDAS if c not in corr.columns]
    if faltan:
        raise ValueError(f"gs_correccion_2027_GS_C.csv no contiene las columnas "
                         f"requeridas: {faltan}")
    corr["_canon"] = corr["Departamento"].map(clean_depto_name)
    print(f"    leido: {len(corr)} filas, {len(corr.columns) - 1} columnas de datos")
    return corr


# ── Validaciones previas a la escritura ──────────────────────────────────────

def validar_vector(corr):
    """Verifica la integridad de datos, totales y anclas del vector C antes de escribir.

    Comprueba que el conjunto abarque exactamente 28 filas (los 27 departamentos
    del modelo más San Andrés), que no haya duplicados ni departamentos inválidos,
    que la redistribución respete el total nacional de recaudo y de piso legal
    (tolerancia de máximo $1 peso por redondeo), y que los valores para
    Antioquia y Cundinamarca coincidan con los calculados en la Fase 3a.

    Args:
        corr (pd.DataFrame): Tabla cargada desde el CSV de la Fase 3a.

    Raises:
        ValueError: Si alguna prueba de consistencia numérica o territorial falla.
    """
    print("\nVALIDACIONES DEL VECTOR C (antes de tocar el workbook; tolerancia +-$1):")
    check(len(corr) == 28, "28 filas = 27 departamentos del modelo + SAN ANDRES",
          f"n={len(corr)}")
    check(int(corr["En_Universo_Modelo"].sum()) == 27,
          "27 filas dentro del universo del modelo (En_Universo_Modelo)")
    san = corr[corr["_canon"] == "SAN ANDRES"]
    check(len(san) == 1 and not bool(san["En_Universo_Modelo"].iloc[0]),
          "SAN ANDRES presente y marcado FUERA del universo (EXCLUDED_ISLAS; "
          "incluido para cerrar el total oficial)")
    check(not corr["Departamento"].duplicated().any(),
          "Departamentos sin duplicados")
    check(not corr["_canon"].isin(["BOGOTA", "URABA"]).any(),
          "Sin filas BOGOTA/URABA (ya consolidadas en CUNDINAMARCA/ANTIOQUIA)")
    check(not (corr["_canon"] == "").any(),
          "Ningun departamento vacio o invalido tras clean_depto_name")

    sum_c = float(corr["Recaudo_corregido_C"].sum())
    check(abs(sum_c - RECAUDO_2027_TOTAL) <= TOL_1,
          "Suma Recaudo_corregido_C == total oficial (cero-suma)",
          f"suma={money(sum_c)} vs {money(RECAUDO_2027_TOTAL)}")
    check(abs(sum_c * PISO_FRACCION - PISO_50_TOTAL) <= TOL_1,
          "Suma Recaudo_corregido_C x 0.50 == piso total",
          f"piso={money(sum_c * PISO_FRACCION)} vs {money(PISO_50_TOTAL)}")
    check(abs(float(corr["Piso_50_C"].sum()) - PISO_50_TOTAL) <= TOL_1,
          "Suma columna Piso_50_C == piso total", money(float(corr["Piso_50_C"].sum())))
    dif_piso = (corr["Piso_50_C"] - corr["Recaudo_corregido_C"] * PISO_FRACCION).abs().max()
    check(dif_piso <= TOL_1,
          "Columna Piso_50_C == 0.50 x Recaudo_corregido_C por fila",
          f"max|dif|={dif_piso:.4f}")
    delta_oficial = corr["Recaudo_corregido_C"] - corr["Recaudo_2027_oficial"]
    check(abs(float(delta_oficial.sum())) <= TOL_1,
          "Cero-suma vs oficial: la bolsa no cambia, solo se redistribuye la base",
          f"suma deltas={money(float(delta_oficial.sum()))}")
    delta_b = corr["Recaudo_corregido_C"] - corr["Recaudo_corregido_B"]
    check(abs(float(delta_b.sum())) <= TOL_1,
          "Cero-suma vs variante B: C solo redistribuye el Bogota-origen, no inventa base",
          f"suma deltas={money(float(delta_b.sum()))}")

    # Anclas contra la salida validada de la Fase 3a (departamentos mayores)
    for depto, (recaudo, piso) in ANCLAS_3A.items():
        fila = corr[corr["_canon"] == depto]
        check(len(fila) == 1, f"Ancla Fase 3a: {depto} presente en el vector")
        r = fila.iloc[0]
        check(abs(float(r["Recaudo_corregido_C"]) - recaudo) <= TOL_1,
              f"Ancla Fase 3a {depto}: Recaudo_corregido_C",
              f"{money(float(r['Recaudo_corregido_C']))} vs {money(recaudo)}")
        check(abs(float(r["Piso_50_C"]) - piso) <= TOL_1,
              f"Ancla Fase 3a {depto}: Piso_50_C",
              f"{money(float(r['Piso_50_C']))} vs {money(piso)}")
    piso_ant = float(corr.loc[corr["_canon"] == "ANTIOQUIA", "Piso_50_C"].iloc[0])
    piso_cun = float(corr.loc[corr["_canon"] == "CUNDINAMARCA", "Piso_50_C"].iloc[0])
    print(f"    [INFO] Gap piso CUN - ANT = {money(piso_cun - piso_ant)}  "
          "(ESPERADO ~+$81,3M: Cundinamarca es el abastecedor dominante real de "
          "las hortalizas de Bogota; aceptado por la usuaria al cerrar la Fase 3a)")


def _consolidar_etapa0(df):
    """Consolida Bogotá en Cundinamarca y Urabá en Antioquia en tablas sin procesar.

    Aplica la regla territorial del modelo para agrupar los registros de Bogotá
    dentro de Cundinamarca y los de Urabá dentro de Antioquia. En tablas que ya
    vienen consolidadas no realiza cambios.

    Args:
        df (pd.DataFrame): Tabla con columnas 'Departamento' y 'Valor'.

    Returns:
        pd.DataFrame: Nueva tabla con los valores consolidados territorialmente.
    """
    df = df.copy()
    for origen, destino in {"BOGOTA": "CUNDINAMARCA", "URABA": "ANTIOQUIA"}.items():
        fila = df[df["Departamento"] == origen]
        if fila.empty:
            continue
        valor = float(fila["Valor"].iloc[0])
        df.loc[df["Departamento"] == destino, "Valor"] = (
            df.loc[df["Departamento"] == destino, "Valor"] + valor
        )
        df = df[df["Departamento"] != origen].copy()
    return df.reset_index(drop=True)


def validar_drift(corr):
    """Verifica que el libro de Excel no haya cambiado respecto a las bases esperadas.

    Lee en modo solo lectura las hojas 'Proyeccion_Recaudo' (base oficial) y
    'Proyeccion_Recaudo_GS_B' (base previa de producción), confirmando que sumen
    el total nacional y coincidan departamento a departamento con los datos del
    vector CSV (tolerancia de máximo $1 peso por redondeo).

    Args:
        corr (pd.DataFrame): Tabla cargada desde el CSV de la Fase 3a.

    Returns:
        dict[str, pd.DataFrame]: Diccionario con las lecturas iniciales de las
        hojas 'oficial' y 'gs_b' para verificar su integridad tras la escritura.

    Raises:
        ValueError: Si las hojas del libro de Excel presentan discrepancias
        frente al vector esperado.
    """
    print(f"\nDRIFT GUARD (hojas ACTUALES del workbook vs vector de la Fase 3a; "
          "lectura read-only):")
    antes = {}

    # Hoja oficial 'Proyeccion_Recaudo' (domicilio puro): el CSV debe cerrar
    # contra ella depto a depto (tras la Etapa 0 de consolidacion).
    oficial = _leer_hoja_depto_valor(HOJA_OFICIAL)
    check(abs(float(oficial["Valor"].sum()) - RECAUDO_2027_TOTAL) <= TOL_1,
          "La hoja oficial 'Proyeccion_Recaudo' cierra el total oficial",
          money(float(oficial["Valor"].sum())))
    ofi = _consolidar_etapa0(oficial).set_index("Departamento")["Valor"]
    csvi = corr.set_index("_canon")["Recaudo_2027_oficial"]
    check(abs(float(csvi.sum()) - float(ofi.sum())) <= TOL_1,
          "Suma Recaudo_2027_oficial (CSV) == suma de la hoja oficial ACTUAL "
          "(consolidada canonica)",
          f"csv={money(float(csvi.sum()))} vs hoja={money(float(ofi.sum()))}")
    check(set(ofi.index) <= set(csvi.index),
          "Cada departamento de la hoja oficial existe en el vector CSV",
          f"solo_hoja={sorted(set(ofi.index) - set(csvi.index))}")
    dif = (csvi.sort_index() - ofi.reindex(csvi.index).fillna(0.0).sort_index()).abs().max()
    check(dif <= TOL_1, "Drift guard oficial depto a depto (consolidado canonico)",
          f"max|dif|={dif:.4f} (tol +-${TOL_1:,.0f})")
    antes["oficial"] = oficial

    # Hoja de produccion GS_B (base ACTUAL del piso): el vector C debe estar
    # anclado sobre ESA base (su columna Recaudo_corregido_B).
    gs_b = _leer_hoja_depto_valor(HOJA_BASE_ACTUAL)
    check(abs(float(gs_b["Valor"].sum()) - RECAUDO_2027_TOTAL) <= TOL_1,
          f"La hoja '{HOJA_BASE_ACTUAL}' (base ACTIVA de produccion) cierra el "
          f"total oficial", money(float(gs_b["Valor"].sum())))
    b_hoja = gs_b.set_index("Departamento")["Valor"]
    csvb = corr.set_index("_canon")["Recaudo_corregido_B"]
    check(set(b_hoja.index) <= set(csvb.index),
          "Cada departamento de la hoja GS_B existe en el vector CSV",
          f"solo_hoja={sorted(set(b_hoja.index) - set(csvb.index))}")
    dif_b = (csvb.sort_index() - b_hoja.reindex(csvb.index).fillna(0.0).sort_index()).abs().max()
    check(dif_b <= TOL_1,
          "Ancla B: Recaudo_corregido_B (CSV) == hoja 'Proyeccion_Recaudo_GS_B' "
          "depto a depto (el vector C esta anclado sobre la base en produccion)",
          f"max|dif|={dif_b:.4f} (tol +-${TOL_1:,.0f})")
    antes["gs_b"] = gs_b
    return antes


def imprimir_movers(corr):
    """Imprime en consola los departamentos con mayores variaciones entre Variante B y C.

    Muestra el impacto en pesos y en porcentaje sobre la base de recaudo y el
    piso legal del 50%, destacando los departamentos que reciben mayor
    redistribución por abastecimiento físico y la reducción en Cundinamarca.

    Args:
        corr (pd.DataFrame): Tabla con el vector de la Fase 3a.

    Raises:
        ValueError: Si alguno de los departamentos clave no aparece en la tabla.
    """
    corr = corr.assign(delta_base_C=corr["Recaudo_corregido_C"] - corr["Recaudo_corregido_B"])
    print("\n[MOVERS: variante B -> variante C] delta de base = Recaudo_corregido_C - "
          "Recaudo_corregido_B (informativo, SIN assert):")
    print("  Movers esperados segun la Fase 3a:")
    for depto, esperado in MOVERS_ESPERADOS.items():
        fila = corr[corr["_canon"] == depto]
        if fila.empty:
            raise ValueError(f"El CSV no contiene el mover esperado {depto!r}")
        r = fila.iloc[0]
        print(f"    {depto:18s} {money(r['Recaudo_corregido_B']):>18s} -> "
              f"{money(r['Recaudo_corregido_C']):>18s}  "
              f"d_base={money(r['delta_base_C']):>20s} (esperado ~{money0(esperado)})  "
              f"d_piso_50={money(r['delta_piso_C']):>20s}  ({r['pct_C']:+.2f}%)")
    print("  TOP 8 por |delta base| (lo que hay en el CSV):")
    top = corr.reindex(corr["delta_base_C"].abs().sort_values(ascending=False).index).head(8)
    for _, r in top.iterrows():
        print(f"    {r['Departamento']:20s} {money(r['Recaudo_corregido_B']):>18s} -> "
              f"{money(r['Recaudo_corregido_C']):>18s}  "
              f"d_base={money(r['delta_base_C']):>20s}  "
              f"d_piso_50={money(r['delta_piso_C']):>20s}  ({r['pct_C']:+.2f}%)")
    san = corr[corr["_canon"] == "SAN ANDRES"].iloc[0]
    print(f"    (SAN ANDRES, fuera del universo: d_base={money(san['delta_base_C'])})")


# ── Backup y escritura ────────────────────────────────────────────────────────

def crear_backup():
    """Crea una copia de seguridad del libro Excel antes de realizar modificaciones.

    Guarda un duplicado exacto en data/backups/ con marca temporal. Si ya existiera
    un archivo para el mismo segundo, agrega un consecutivo para evitar sobreescritura.

    Returns:
        Path: Ruta a la copia de seguridad generada.

    Raises:
        ValueError: Si el archivo de respaldo no se crea o no tiene el mismo tamaño.
    """
    print(f"\n[2] BACKUP de seguridad ANTES de escribir ({WORKBOOK.relative_to(REPO_ROOT)}):")
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = BACKUP_DIR / f"Data_Parametros_2027_backup_{stamp}.xlsx"
    n = 1
    while backup.exists():
        # Si coincide la estampa en el mismo segundo, se añade un sufijo consecutivo
        backup = BACKUP_DIR / f"Data_Parametros_2027_backup_{stamp}_{n}.xlsx"
        n += 1
    shutil.copy2(WORKBOOK, backup)
    check(backup.exists() and backup.stat().st_size == WORKBOOK.stat().st_size,
          "Backup creado, mismo tamano que el original",
          f"{backup.name} ({backup.stat().st_size:,} bytes)")
    print(f"    Ruta del backup: {backup}")
    return backup


def escribir_hoja(corr):
    """Escribe la hoja 'Proyeccion_Recaudo_GS_C' en el libro de parámetros de 2027.

    Si la hoja ya existe la reemplaza limpiamente para asegurar un resultado
    idempotente. Escribe únicamente las columnas [Departamento, Valor] con los
    valores de Recaudo_corregido_C, sin alterar ninguna otra pestaña del libro.

    Args:
        corr (pd.DataFrame): Tabla con las columnas 'Departamento' y 'Recaudo_corregido_C'.

    Returns:
        set[str]: Conjunto con los nombres de las pestañas previas a la escritura.
    """
    print(f"\n[3] Escritura de la hoja NUEVA '{HOJA_NUEVA}' en {WORKBOOK.name}:")
    # Carga el libro existente, inserta o reemplaza la hoja y guarda los cambios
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
        ws.cell(row=fila, column=2).value = float(r["Recaudo_corregido_C"])
        fila += 1
    wb.save(WORKBOOK)
    print(f"    {len(corr)} filas escritas: [Departamento, Valor] = Recaudo_corregido_C")
    print(f"    hojas: {len(hojas_antes)} -> {len(wb.sheetnames)} "
          "(ninguna otra hoja fue tocada)")
    return hojas_antes


# ── Verificacion post-escritura ──────────────────────────────────────────────

def _hoja_intacta(nombre, df_antes):
    """Relee una pestaña del libro para verificar que no sufrió modificaciones.

    Compara los nombres de departamento y los valores monetarios antes y después
    de la escritura, asegurando una diferencia máxima de $1 peso por redondeo.

    Args:
        nombre (str): Nombre de la pestaña en el archivo Excel.
        df_antes (pd.DataFrame): Datos capturados antes de la modificación.

    Raises:
        ValueError: Si la pestaña presenta cambios en departamentos o valores.
    """
    df_despues = _leer_hoja_depto_valor(nombre)
    check(sorted(df_antes["Departamento"]) == sorted(df_despues["Departamento"]),
          f"Hoja '{nombre}' INTACTA: mismos departamentos tras la escritura")
    a = df_antes.set_index("Departamento")["Valor"].sort_index()
    d = df_despues.set_index("Departamento")["Valor"].reindex(a.index).sort_index()
    dif = (a - d).abs().max()
    check(dif <= TOL_1, f"Hoja '{nombre}' INTACTA: valores identicos tras la escritura",
          f"max|dif|={dif:.10f} (tol +-${TOL_1:,.0f})")


def verificar_postescritura(corr, hojas_antes, antes):
    """Realiza la auditoría de calidad releyendo el archivo Excel desde disco.

    Comprueba que el libro solo haya incorporado la nueva hoja, que esta sea
    legible por el lector del modelo (_leer_hoja_depto_valor), que sus 28 registros
    (los 27 departamentos del modelo más San Andrés) coincidan fila por fila con el
    vector CSV y que las pestañas preexistentes sigan intactas.

    Args:
        corr (pd.DataFrame): Tabla de referencia con el vector corregido.
        hojas_antes (set[str]): Nombres de las pestañas previas a la escritura.
        antes (dict[str, pd.DataFrame]): Datos leídos previamente de las pestañas
            oficial y GS_B.

    Raises:
        ValueError: Si la estructura, valores o integridad del archivo no coinciden.
    """
    print("\n[4] VERIFICACION POST-ESCRITURA (re-lectura del workbook desde disco):")
    xl = pd.ExcelFile(WORKBOOK)
    check(set(xl.sheet_names) == hojas_antes | {HOJA_NUEVA},
          "El workbook solo gano la hoja nueva (ninguna hoja eliminada ni renombrada)",
          f"hojas={xl.sheet_names}")

    # Lectura de verificación usando el lector del sistema
    df = _leer_hoja_depto_valor(HOJA_NUEVA)
    check(list(df.columns) == ["Departamento", "Valor"],
          "Legible por _leer_hoja_depto_valor (src/parametros_2027.py): [Departamento, Valor]")
    check(len(df) == 28, "La hoja nueva entrega 28 departamentos (27 del modelo + SAN ANDRES)",
          f"n={len(df)}")
    check(abs(float(df["Valor"].sum()) - RECAUDO_2027_TOTAL) <= TOL_1,
          "La hoja nueva cierra el total oficial",
          f"suma={money(float(df['Valor'].sum()))} vs {money(RECAUDO_2027_TOTAL)}")
    check(set(df["Departamento"]) == set(corr["_canon"]),
          "Mismos departamentos que el vector de la Fase 3a",
          f"solo_hoja={sorted(set(df['Departamento']) - set(corr['_canon']))}, "
          f"solo_csv={sorted(set(corr['_canon']) - set(df['Departamento']))}")

    # Comprobación de paridad fila a fila (tolerancia máxima de $1 peso por redondeo)
    hoja_idx = df.set_index("Departamento")["Valor"]
    csv_idx = corr.set_index("_canon")["Recaudo_corregido_C"]
    dif = (hoja_idx.sort_index() - csv_idx.reindex(hoja_idx.index).sort_index()).abs().max()
    check(dif <= TOL_1,
          "Paridad por fila: hoja nueva == Recaudo_corregido_C del CSV (tol +-$1 por fila)",
          f"max|dif|={dif:.4f}")

    # Comprobación de que las hojas oficiales permanecen sin cambios
    _hoja_intacta(HOJA_BASE_ACTUAL, antes["gs_b"])
    _hoja_intacta(HOJA_OFICIAL, antes["oficial"])


def imprimir_rollback(backup):
    """Imprime los pasos de restauración en caso de requerir revertir los cambios.

    Describe tres niveles de rollback: eliminar únicamente la hoja nueva en Excel,
    restaurar el archivo completo desde la copia de seguridad, o revertir la
    configuración del cargador en el código.

    Args:
        backup (Path): Ruta al archivo de copia de seguridad generado.
    """
    print("\n" + "=" * 100)
    print("ROLLBACK (3 niveles, del mas leve al mas grave):")
    print(f"  1. Solo la hoja nueva: abrir {WORKBOOK.name} en Excel y ELIMINAR la hoja "
          f"'{HOJA_NUEVA}'.")
    print(f"     (Las hojas '{HOJA_OFICIAL}' y '{HOJA_BASE_ACTUAL}' nunca fueron "
          f"modificadas por este script.)")
    print(f"  2. Workbook completo: restaurar el backup de este run (PowerShell):")
    print(f"        Copy-Item -LiteralPath \"{backup}\" -Destination \"{WORKBOOK}\" -Force")
    print(f"  3. Loader: si el paso posterior ya apunto la constante de hoja del loader "
          f"(src/config.py)")
    print(f"     a '{HOJA_NUEVA}', devolverla a '{HOJA_BASE_ACTUAL}'. Mientras eso no "
          f"ocurra, el")
    print(f"     pipeline sigue leyendo '{HOJA_BASE_ACTUAL}' y el modelo no cambia en nada.")


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    """Ejecuta el procedimiento completo de la Fase 3b para la Variante C.

    Coordina la carga del vector, validaciones matemáticas y territoriales,
    creación del respaldo, escritura de la nueva hoja en el libro Excel,
    verificación posterior e impresión de instrucciones de restauración.

    Raises:
        ValueError: Si falla cualquiera de las comprobaciones de consistencia.
        PermissionError: Si el archivo Excel se encuentra bloqueado por otro proceso.
    """
    print("=" * 100)
    print("FASE 3b — APLICAR CORRECCION GS (VARIANTE C): HOJA NUEVA "
          "'Proyeccion_Recaudo_GS_C'")
    print("(piso legal 50% hacia recaudo ORIGEN, Art. 8 Ley 118/1994; Bogota-origen")
    print(" redistribuido por abastecimiento SIPSA del mercado de Bogota 2024-2025;")
    print(" las hojas 'Proyeccion_Recaudo' y 'Proyeccion_Recaudo_GS_B' NO se tocan;")
    print(" el loader NO se repunta en este paso)")
    print("=" * 100)
    print(f"Workbook destino  : {WORKBOOK}")
    print(f"Vector C (Fase 3a): {CSV_CORRECCION}")
    print(f"Bogota-origen 2027 redistribuido: {money(BOGOTA_ORIGEN_2027)} "
          "(F $1.702,4M / H $1.060,3M / Otros $73,4M)")

    corr = cargar_csv()
    validar_vector(corr)
    antes = validar_drift(corr)
    imprimir_movers(corr)

    backup = crear_backup()                  # solo si TODO lo anterior paso
    hojas_antes = escribir_hoja(corr)
    verificar_postescritura(corr, hojas_antes, antes)
    imprimir_rollback(backup)

    print("\n" + "=" * 100)
    print(f"[OK] Hoja '{HOJA_NUEVA}' escrita en {WORKBOOK.name} "
          f"(28 filas; total {money(RECAUDO_2027_TOTAL)}).")
    print(f"[OK] Backup en: {backup}")
    print(f"[OK] Las hojas '{HOJA_OFICIAL}' y '{HOJA_BASE_ACTUAL}' y el resto del "
          f"workbook quedaron intactos.")
    print("=" * 100)


if __name__ == "__main__":
    try:
        main()
    except PermissionError as e:
        print(f"\nERROR: no se pudo escribir {WORKBOOK.name} "
              f"(¿abierto o bloqueado en Excel?): {e}")
        print("Cierre el archivo en Excel y vuelva a ejecutar: "
              "python scripts\\aplicar_correccion_gs_c.py")
        print("No quedo ningun estado parcial: el workbook original no fue modificado "
              "en este intento")
        print("(si llego a crearse, el backup de data\\backups es solo una copia y no "
              "hace dano).")
        sys.exit(1)
