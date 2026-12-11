# -*- coding: utf-8 -*-
r"""Propagación de la corrección de Grandes Superficies (Variante B) a datos de entrada ML.

Este script traslada la corrección de recaudo de Grandes Superficies (GS) calculada
bajo la Variante B hacia los datos de entrada por domicilio del modelo de Machine Learning.
Genera un archivo nuevo e independiente (`data/Proyeccion_recaudo_domicilio_GS_B_2027.xlsx`)
a partir de `data/Proyeccion_recaudo_domicilio_2027.xlsx`, manteniendo el archivo original intacto.

Contexto y Justificación:
    - En los datos oficiales, las grandes cadenas comerciales registran su recaudo en sus
      sedes fiscales (principalmente Bogotá D.C., Antioquia y Atlántico), a pesar de que los
      productos agrícolas se originan en el campo a lo largo de los departamentos.
    - El modelo ML utiliza las variables de recaudo por origen y por domicilio para calcular
      la necesidad de fomento (sF = max(0, Origen - Domicilio)). Si el recaudo por domicilio
      mantiene la concentración en las sedes, se distorsionaría la equidad asignada.
    - Este script aplica una corrección de balance cero (suma neta cero con margen máximo
      de $1 peso por redondeo): descuenta a las sedes la porción no atribuida localmente
      y añade el recaudo atribuido a cada departamento productor.

Detalles de Implementación:
    1. Sedes fiscales: Las 8 grandes cadenas comerciales tienen sede en Bogotá D.C., Antioquia o
       Atlántico. La remoción correspondiente a Bogotá se descuenta en la fila BOGOTÁ D.C.
    2. Manejo de Chocó: El origen atribuido a Chocó ($30.246,37 COP) no posee fila en el archivo
       de entrada del modelo; para preservar el total exacto (suma neta cero con margen máximo
       de $1 peso por redondeo), dicho monto se compensa en la deducción de Bogotá D.C.
    3. Validación y seguridad: Valida que ningún valor quede en cero o negativo, crea un respaldo
       automático con fecha y hora del archivo original, y verifica la correcta lectura
       simulando el cargador del pipeline.

Referencia Metodológica:
    Para consultar la formulación matemática detallada y el cálculo de la Variante B,
    consulte la documentación técnica en `docs/scripts/metodologia_variantes_a_b_gs.md`.

Uso:
    python scripts/aplicar_correccion_gs_ml.py
"""

import shutil
import sys
import unicodedata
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

from src.wrangling import clean_depto_name  # noqa: E402
from src.data_loader import _normalize_domicilio_depto  # noqa: E402

# ── Constantes de validación (tolerancias en COP) ────────────────────────────
TOL_1 = 1.0        # Tolerancia de máximo $1 peso por diferencias de redondeo
TOL_CENT = 0.01    # Tolerancia de 1 centavo para verificación de relectura en disco

# Anclas de validación para contrastar los valores calculados contra cifras de referencia
GS_ORIG_2027_TOTAL = 6_472_459_651        # Total de Grandes Superficies por origen 2027
ML_TOTAL_FILA = 65_666_527_207.99         # Fila TOTAL en el archivo original de recaudo
PIN_REMOCION_ANT = 1_787_925_411.89       # Remoción calculada para Antioquia (sede Éxito)
PIN_REMOCION_ATL = 1_392_987_832.93       # Remoción calculada para Atlántico (sede Olímpica)
PIN_REMOCION_BOG = 3_291_546_405.86       # Remoción calculada para Bogotá D.C. (6 cadenas)
PIN_RESIDUO_CHOCO = 30_246.37             # Origen atribuido a Chocó en segmentación
PIN_ORIGEN_BOGOTA = 2_836_117_512.07      # Origen atribuido a Bogotá D.C. en segmentación
N_ML_FILAS = 28                           # 28 filas departamentales (25 departamentos base + BOGOTÁ D.C. + URABÁ + SAN ANDRÉS)

# ── Rutas ────────────────────────────────────────────────────────────────────
DATA_DIR = REPO_ROOT / "data"
SRC = DATA_DIR / "Proyeccion_recaudo_domicilio_2027.xlsx"
DST = DATA_DIR / "Proyeccion_recaudo_domicilio_GS_B_2027.xlsx"
CSV_CORRECCION = DATA_DIR / "results" / "analisis_gs" / "gs_correccion_2027.csv"
CSV_SEGMENTACION = DATA_DIR / "results" / "analisis_gs" / "gs_segmentacion_2027.csv"
CFH_ASCII = "Proyeccion CFH 2027.xlsx"
CFH_HOJA_SEDES = "PROYECCION DOMICILIO GS"
BACKUP_DIR = DATA_DIR / "backups"          # Copias de seguridad automáticas previas a la generación

# Columnas requeridas
COLS_CORRECCION = ["Departamento", "GS_dom_2027", "GS_orig_variante_B",
                   "Recaudo_2027_oficial", "Recaudo_corregido_B"]
COLS_SEGMENTACION = ["Superficie", "Departamento", "Frutas", "Hortalizas", "Otros", "Total_General"]

# Identificadores de las 8 cadenas de Grandes Superficies
FULL_REC_NAMES = {
    "ALMACENES EXITO S.A.", "CENCOSUD COLOMBIA S.A.",
    "COLOMBIANA DE COMERCIO SA SIGLAS CORBETA SA Y/O ALKOSTO SA", "D1 S A S",
    "JERONIMO MARTINS COLOMBIA S.A.S.", "MAKRO SUPERMAYORISTA S A S",
    "PRICESMART COLOMBIA S.A.S.", "SUPERTIENDAS Y DROGUERIAS OLIMPICA S.A.",
}
RECAUDADORES = ["EXITO", "OLIMPICA", "JMARTINS", "D1", "CENCOSUD", "CORBETA", "PRICESMART", "MAKRO"]

# Consolidación de subregiones en departamentos principales
CONS_DEPTO = {"BOGOTA": "CUNDINAMARCA", "URABA": "ANTIOQUIA", "GUAJIRA": "LA GUAJIRA"}

# Sedes fiscales esperadas para las 8 cadenas comerciales
SEDES_ESPERADAS = {"ANTIOQUIA", "ATLANTICO", "BOGOTA D.C"}


# ── Helpers ──────────────────────────────────────────────────────────────────

def strip_accents(text):
    r"""Elimina tildes y caracteres diacríticos de una cadena de texto.

    Args:
        text (str | Any): Texto o valor a procesar.

    Returns:
        str: Texto resultante sin tildes ni marcas diacríticas.
    """
    s = unicodedata.normalize("NFD", str(text))
    return "".join(c for c in s if not unicodedata.combining(c))


def norm(text):
    r"""Normaliza un texto a mayúsculas, sin acentos y sin espacios adicionales.

    Args:
        text (str | Any): Texto o valor a normalizar.

    Returns:
        str: Texto en mayúsculas, limpio de acentos y sin espacios en los extremos.
    """
    return strip_accents(text).upper().strip()


def canon(raw):
    r"""Obtiene el nombre canónico de un departamento consolidando subregiones.

    Args:
        raw (str | Any): Nombre crudo del departamento o subregión.

    Returns:
        str: Nombre normalizado correspondiente a los 27 departamentos del modelo.
    """
    t = clean_depto_name(raw)
    # Se eliminan diacríticos de la 'ñ' (descomponiendo N + tilde) para que 'NARIÑO'
    # y 'NARINO' coincidan en la misma clave normalizada.
    t = strip_accents(t)
    return CONS_DEPTO.get(t, t)


def key_ml(raw):
    r"""Genera la clave normalizada para las filas del archivo de recaudo por domicilio.

    Limpia el nombre del departamento y elimina acentos y marcas diacríticas (incluyendo
    la 'ñ' para coincidir con fuentes ASCII). A diferencia de canon(), no consolida
    Bogotá D.C. ni Urabá porque en el archivo de entrada son filas independientes.

    Args:
        raw (str | Any): Nombre del departamento o subregión en la fila.

    Returns:
        str: Clave normalizada en mayúsculas sin tildes ni acentos.
    """
    return strip_accents(clean_depto_name(raw))


def rec_key(name):
    r"""Identifica el identificador corto de una de las 8 cadenas de Grandes Superficies.

    Args:
        name (str): Razón social o nombre comercial del recaudador.

    Returns:
        str | None: Clave corta de la cadena (ej. 'EXITO', 'OLIMPICA') o None si no coincide.
    """
    n = " ".join(norm(name).split())
    for k in ("EXITO", "OLIMPICA", "JERONIMO", "CENCOSUD", "CORBETA", "PRICESMART", "MAKRO", "D1"):
        if k in n:
            return {"JERONIMO": "JMARTINS"}.get(k, k)
    return None


def money(x):
    r"""Formatea un número como cifra monetaria en pesos con dos decimales.

    Args:
        x (float | int): Valor monetario a formatear.

    Returns:
        str: Cadena formateada con comas para miles y dos decimales.
    """
    return f"{x:,.2f}"


def check(cond, label, detail=""):
    r"""Verifica una condición obligatoria y detiene la ejecución si no se cumple.

    Args:
        cond (bool): Condición lógica a evaluar.
        label (str): Descripción de la validación realizada.
        detail (str, optional): Detalle informativo o valores de contraste. Por defecto "".

    Raises:
        ValueError: Si la condición es falsa.
    """
    status = "PASS" if cond else "FAIL"
    print(f"  [{status}] {label}" + (f"  ->  {detail}" if detail else ""))
    if not cond:
        raise ValueError(f"VALIDACION FALLIDA: {label}  ->  {detail}")


def find_xlsx(folder, target_ascii):
    r"""Localiza un archivo Excel en una carpeta comparando nombres normalizados.

    Args:
        folder (Path | str): Directorio donde buscar el archivo.
        target_ascii (str): Nombre esperado del archivo a encontrar.

    Returns:
        Path: Ruta hacia el archivo encontrado.

    Raises:
        FileNotFoundError: Si no se encuentra ningún archivo coincidente en la carpeta.
    """
    for p in Path(folder).glob("*.xlsx"):
        if norm(p.name) == norm(target_ascii):
            return p
    raise FileNotFoundError(f"No se encontro {target_ascii} en {folder}")


def sheet_by_norm(xl, pattern_ascii):
    r"""Obtiene el nombre exacto de una hoja en un libro Excel por coincidencia aproximada.

    Args:
        xl (pd.ExcelFile): Objeto de Excel abierto.
        pattern_ascii (str): Nombre de la hoja buscada sin importar mayúsculas o acentos.

    Returns:
        str: Nombre real de la hoja en el libro.

    Raises:
        ValueError: Si no existe coincidencia o si hay más de una hoja que coincide.
    """
    hits = [s for s in xl.sheet_names if norm(s) == norm(pattern_ascii)]
    if len(hits) != 1:
        raise ValueError(f"Hoja {pattern_ascii!r}: {len(hits)} coincidencias en {xl.sheet_names}")
    return hits[0]


# ── [1] Carga de datos de recaudo ML (SOLO lectura) ───────────────────────────

def cargar_ml():
    r"""Carga en modo solo lectura el archivo de recaudo proyectado por domicilio para 2027.

    Lee el archivo de entrada del modelo, valida que contenga la estructura esperada
    (encabezados, 28 filas departamentales y 1 fila de total), y asegura que los
    valores sean numéricos positivos.

    Returns:
        dict: Diccionario con la estructura de datos leída:
            - "df" (pd.DataFrame): Filas departamentales del archivo.
            - "depto_col" (str): Nombre de la columna de departamento.
            - "val_col" (str): Nombre de la columna de recaudo.
            - "labels" (list[str]): Nombres originales de los departamentos.
            - "keys" (list[str]): Claves normalizadas de los departamentos.
            - "antes" (dict[str, float]): Valores originales indexados por clave.
            - "suma_filas" (float): Suma total de las 28 filas departamentales.
            - "total_fila" (float): Valor de la fila TOTAL registrada en el archivo.

    Raises:
        ValueError: Si el archivo no existe, no contiene la hoja 'Hoja1', o si la estructura
            o cantidad de filas difiere de lo esperado.
    """
    print(f"\n[1] Universo ML (solo lectura): {SRC.relative_to(REPO_ROOT)}")
    if not SRC.exists():
        raise ValueError(f"No existe {SRC}")
    xl = pd.ExcelFile(SRC)
    check(xl.sheet_names == ["Hoja1"], "El archivo ML tiene una unica hoja 'Hoja1'",
          f"hojas={xl.sheet_names}")

    raw = pd.read_excel(SRC, header=0)
    check(list(raw.columns) == ["DEPARTAMENTO/SUBREGIÓN DOMICILIO RECAUDADOR",
                                "TOTAL RECAUDO PROYECTADO VIGENCIA 2027"],
          "Encabezados exactos del archivo ML", str(list(raw.columns)))
    depto_col, val_col = raw.columns[0], raw.columns[1]

    es_total = raw[depto_col].astype(str).str.upper().str.contains("TOTAL", na=False)
    totales = raw[es_total]
    deptos = raw[~es_total].copy()
    check(len(totales) == 1, "Exactamente 1 fila TOTAL", f"n={len(totales)}")
    check(len(deptos) == N_ML_FILAS,
          f"{N_ML_FILAS} filas de departamento (universo propio del ML: 25 compartidas "
          "+ BOGOTA D.C. + URABA + SAN ANDRES)",
          f"n={len(deptos)}")
    check(deptos[val_col].notna().all() and (deptos[val_col] > 0).all(),
           "Todas las filas depto tienen valor > 0")

    deptos["_key"] = deptos[depto_col].map(key_ml)
    check(not (deptos["_key"] == "").any(), "Ninguna etiqueta depto vacia o invalida")
    check(not deptos["_key"].duplicated().any(), "Etiquetas depto sin duplicados (tras normalizar)",
          str(sorted(deptos.loc[deptos['_key'].duplicated(keep=False), depto_col].tolist())))

    total_fila = float(totales.iloc[0][val_col])
    check(abs(total_fila - ML_TOTAL_FILA) <= TOL_1,
          "Drift guard: fila TOTAL del archivo ML == valor conocido de la Fase 2b",
          f"total={money(total_fila)} vs {money(ML_TOTAL_FILA)}")
    suma_filas = float(deptos[val_col].sum())
    print(f"    suma de las {N_ML_FILAS} filas depto = {money(suma_filas)}")
    print(f"    fila TOTAL = {money(total_fila)} (brecha preexistente fila TOTAL vs suma: "
          f"{money(total_fila - suma_filas)} — condicion del archivo original, NO se toca; "
          "el loader descarta la fila TOTAL)")
    return {"df": deptos, "depto_col": depto_col, "val_col": val_col,
            "labels": deptos[depto_col].tolist(), "keys": deptos["_key"].tolist(),
            "antes": {k: float(v) for k, v in zip(deptos["_key"], deptos[val_col])},
            "suma_filas": suma_filas, "total_fila": total_fila}


# ── [2] Vector de correccion (CSVs Fase 1a) ──────────────────────────────────

def cargar_vector():
    r"""Carga los resultados de la corrección de Grandes Superficies de la Fase 1a.

    Lee los archivos CSV de corrección y segmentación generados previamente,
    calcula la relación entre recaudo por origen y domicilio (ratio_B), y valida
    la consistencia de los montos totales (con tolerancia máxima de $1 peso por redondeo).

    Returns:
        dict: Diccionario con los datos del vector de corrección:
            - "corr" (pd.DataFrame): Tabla de corrección departamental de Grandes Superficies.
            - "seg" (pd.DataFrame): Tabla de segmentación por cadena y departamento.
            - "ratio_B" (float): Proporción global entre origen atribuido y recaudo por domicilio.
            - "orig_raw" (pd.Series): Suma de recaudo atribuido por departamento crudo.

    Raises:
        ValueError: Si los archivos CSV no existen o no contienen las columnas requeridas.
    """
    print(f"\n[2] Vector de la Fase 1a: {CSV_CORRECCION.relative_to(REPO_ROOT)} + "
          f"{CSV_SEGMENTACION.relative_to(REPO_ROOT)}")
    for p in (CSV_CORRECCION, CSV_SEGMENTACION):
        if not p.exists():
            raise ValueError(f"No existe {p}; ejecute primero la Fase 1a: "
                             "python scripts\\analisis_gs_2027.py")
    corr = pd.read_csv(CSV_CORRECCION, encoding="utf-8-sig")
    seg = pd.read_csv(CSV_SEGMENTACION, encoding="utf-8-sig")
    faltan = [c for c in COLS_CORRECCION if c not in corr.columns]
    if faltan:
        raise ValueError(f"gs_correccion_2027.csv no contiene las columnas requeridas: {faltan}")
    faltan = [c for c in COLS_SEGMENTACION if c not in seg.columns]
    if faltan:
        raise ValueError(f"gs_segmentacion_2027.csv no contiene las columnas requeridas: {faltan}")

    tot_dom = float(corr["GS_dom_2027"].sum())
    tot_orig = float(corr["GS_orig_variante_B"].sum())
    ratio_B = tot_orig / tot_dom
    print(f"    Sum(GS_dom_2027)        = {money(tot_dom)}")
    print(f"    Sum(GS_orig_variante_B)  = {money(tot_orig)}")
    print(f"    ratio_B = origen/domicilio = {ratio_B:.12f}")

    # Origen atribuido por departamento crudo desde la segmentación de cadenas comerciales
    orig_raw = seg.groupby("Departamento")["Total_General"].sum()
    print(f"    origen por depto crudo: {len(orig_raw)} etiquetas, suma = {money(float(orig_raw.sum()))}")

    # Comprobación de que la segmentación detallada sume exactamente el vector de corrección
    agg = {}
    for k, v in orig_raw.items():
        c = canon(k)
        agg[c] = agg.get(c, 0.0) + float(v)
    corr_canon = {canon(d): float(v) for d, v in zip(corr["Departamento"], corr["GS_orig_variante_B"])}
    check(abs(sum(agg.values()) - tot_orig) <= TOL_1,
           "Segmentacion cruda == suma GS_orig_variante_B (mismo vector de la Fase 1a)",
           f"{money(sum(agg.values()))} vs {money(tot_orig)}")
    for c in sorted(set(agg) | set(corr_canon)):
        dif = abs(agg.get(c, 0.0) - corr_canon.get(c, 0.0))
        check(dif <= TOL_1, f"Origen canonico {c}: segmentacion == gs_correccion",
              f"{money(agg.get(c, 0.0))} vs {money(corr_canon.get(c, 0.0))}")

    # Verificación de identidad: variación neta debe ser igual a -remoción + origen atribuido
    dom_canon = {canon(d): float(v) for d, v in zip(corr["Departamento"], corr["GS_dom_2027"])}
    delta_base = {canon(d): float(b) - float(o) for d, b, o in
                  zip(corr["Departamento"], corr["Recaudo_corregido_B"], corr["Recaudo_2027_oficial"])}
    for c in ("ANTIOQUIA", "ATLANTICO", "CUNDINAMARCA"):
        rem = dom_canon.get(c, 0.0) * ratio_B
        rhs = -rem + corr_canon.get(c, 0.0)
        check(abs(delta_base.get(c, 0.0) - rhs) <= TOL_1,
              f"Identidad Fase 1a en {c}: delta_base_B == -remocion + origen (drift guard del vector)",
              f"delta={money(delta_base.get(c, 0.0))} vs {money(rhs)}")
    check(abs(tot_orig - GS_ORIG_2027_TOTAL) <= TOL_1,
          "Total GS origen 2027 == ancla 6.472.459.651 (+-$1)",
          f"{money(tot_orig)} vs {money(GS_ORIG_2027_TOTAL)}")
    return {"corr": corr, "seg": seg, "ratio_B": ratio_B, "orig_raw": orig_raw}


# ── [3] Sedes crudas por recaudador (archivo CFH, SOLO lectura) ──────────────

def cargar_sedes_cfh(ratio_B, corr):
    r"""Determina las sedes fiscales y calcula la remoción de Grandes Superficies.

    Lee la hoja de recaudo por domicilio del archivo CFH para identificar la sede
    fiscal única de cada una de las 8 cadenas de supermercados, sumando el recaudo
    por sede y calculando el monto a remover según el factor de la Variante B.

    Args:
        ratio_B (float): Proporción de origen sobre domicilio calculada en la Fase 1a.
        corr (pd.DataFrame): Tabla de corrección para comprobación cruzada de datos.

    Returns:
        dict: Diccionario con la información por sede:
            - "dom_label" (dict[str, float]): Recaudo domiciliado por etiqueta de sede.
            - "remocion" (dict[str, float]): Monto de remoción calculado para cada sede.
            - "sede_rec" (dict[str, str]): Departamento sede de cada cadena.

    Raises:
        ValueError: Si hay recaudadores sin clasificar, con sedes múltiples o datos faltantes.
    """
    print(f"\n[3] Sedes GS por recaudador (hoja cruda '{CFH_HOJA_SEDES}' del archivo CFH, solo lectura):")
    cfh = find_xlsx(DATA_DIR, CFH_ASCII)
    print(f"    fuente: {cfh.name}")
    xl = pd.ExcelFile(cfh)
    hoja = sheet_by_norm(xl, CFH_HOJA_SEDES)
    df = pd.read_excel(cfh, sheet_name=hoja, header=0)
    df.columns = [norm(c) for c in df.columns]
    rec_col = df.columns[0]
    col27 = [c for c in df.columns if "2027" in c and c not in (rec_col, "DEPARTAMENTO", "PERIODO")]
    if len(col27) != 1:
        raise ValueError(f"{CFH_HOJA_SEDES}: {len(col27)} columnas 2027: {col27}")
    col27 = col27[0]
    df[rec_col] = df[rec_col].ffill()
    df["DEPARTAMENTO"] = df["DEPARTAMENTO"].ffill()
    df["_rec"] = df[rec_col].map(rec_key)
    if df["_rec"].isna().any():
        raise ValueError(f"{CFH_HOJA_SEDES}: recaudador sin clave: "
                         f"{df.loc[df['_rec'].isna(), rec_col].unique()}")
    matched = {" ".join(norm(v).split()) for v in df[rec_col].unique()}
    desconocidos = matched - FULL_REC_NAMES
    if desconocidos:
        raise ValueError(f"{CFH_HOJA_SEDES}: posible colision de recaudador: {desconocidos}")
    df["_v27"] = pd.to_numeric(df[col27], errors="coerce").fillna(0.0)

    # Comprobación de que cada cadena comercial reporte una única sede fiscal
    por_rec = df.groupby("_rec").agg(sede=("DEPARTAMENTO", lambda s: s.dropna().unique().tolist()))
    multi = por_rec[por_rec["sede"].map(len) > 1]
    check(len(multi) == 0, "Cada recaudador tiene UNA sola sede (depto crudo) en la matriz",
          str(multi.index.tolist()) if len(multi) else "")
    dom_rec = df.groupby("_rec")["_v27"].sum()
    check(set(dom_rec.index) == set(RECAUDADORES), "Los 8 recaudadores GS presentes",
          str(sorted(dom_rec.index)))

    # Identificación de la sede fiscal por recaudador
    sede_rec = {r: por_rec.loc[r, "sede"][0] for r in dom_rec.index}
    print("    [SEDE GS por recaudador, 2027]")
    for r in RECAUDADORES:
        print(f"      {r:10s} sede={norm(sede_rec[r])!r:14s} GS_dom={money(float(dom_rec[r]))}")

    # Agrupación de recaudo domiciliado por sede fiscal
    dom_label = {}
    for r in dom_rec.index:
        lbl = norm(sede_rec[r])
        dom_label[lbl] = dom_label.get(lbl, 0.0) + float(dom_rec[r])
    check(set(dom_label) == SEDES_ESPERADAS,
          "Sedes GS 2027 concentradas en 3 etiquetas crudas (ninguna en CUNDINAMARCA ni URABA — "
          "verificado en la hoja CFH, no asumido)",
          f"sedes={sorted(dom_label)}")
    for lbl in sorted(dom_label):
        print(f"      sede {lbl!r:14s} GS_dom={money(dom_label[lbl])}")

    # Comprobación cruzada del recaudo domiciliado por sede contra el cálculo general
    dom_canon = {canon(d): float(v) for d, v in zip(corr["Departamento"], corr["GS_dom_2027"])}
    agg_canon = {}
    for lbl, v in dom_label.items():
        c = canon(lbl)
        agg_canon[c] = agg_canon.get(c, 0.0) + v
    for c in ("ANTIOQUIA", "ATLANTICO", "CUNDINAMARCA"):
        check(abs(agg_canon.get(c, 0.0) - dom_canon.get(c, 0.0)) <= TOL_1,
              f"GS_dom por sede {c}: hoja CFH cruda == gs_correccion_2027.csv",
              f"{money(agg_canon.get(c, 0.0))} vs {money(dom_canon.get(c, 0.0))}")

    # Cálculo de la remoción proporcional para cada sede bajo la Variante B
    remocion = {lbl: v * ratio_B for lbl, v in dom_label.items()}
    print("    [REMOCION B por sede] GS_dom x ratio_B (variante B):")
    for lbl in sorted(remocion):
        print(f"      {lbl!r:14s} remocion={money(remocion[lbl])}")
    check(abs(remocion["ANTIOQUIA"] - PIN_REMOCION_ANT) <= TOL_1,
          "Ancla: remocion ANTIOQUIA (sede EXITO) == -1.787.925.411,89 "
          "(ancla F2b '-$1.788M'; digitos '1.787.747.xxx' del encargo NO reproducibles — ver reporte)",
          money(remocion["ANTIOQUIA"]))
    check(abs(remocion["ATLANTICO"] - PIN_REMOCION_ATL) <= TOL_1,
          "Ancla: remocion ATLANTICO (sede OLIMPICA) == -1.392.987.832,93 "
          "(ancla F2b '-$1.392.9xx.xxx' EXACTO)",
          money(remocion["ATLANTICO"]))
    check(abs(remocion["BOGOTA D.C"] - PIN_REMOCION_BOG) <= TOL_1,
          "Ancla: remocion bloque Cundinamarca (sede BOGOTA D.C., 6 cadenas) == -3.291.546.405,86 "
          "(ancla F2b '-$3.292M')",
          money(remocion["BOGOTA D.C"]))
    check(abs(sum(remocion.values()) - GS_ORIG_2027_TOTAL) <= TOL_1,
          "Suma de remociones == total GS origen (cero-suma por construccion)",
          money(sum(remocion.values())))
    return {"dom_label": dom_label, "remocion": remocion, "sede_rec": sede_rec}


# ── [4] Construccion del delta por fila ML ───────────────────────────────────

def construir_deltas(ml, vec, sedes):
    r"""Construye el ajuste neto de recaudo para cada fila del archivo de entrada.

    Suma el recaudo por origen a cada departamento productor y descuenta la
    remoción en los departamentos sede. El residuo de Chocó ($30.246,37 COP)
    se neutraliza en Bogotá D.C. para conservar la suma neta cero.

    Args:
        ml (dict): Estructura de datos del archivo de recaudo original.
        vec (dict): Datos del vector de corrección y recaudo por origen.
        sedes (dict): Datos de sedes fiscales y montos de remoción.

    Returns:
        dict: Diccionario con los resultados del ajuste:
            - "delta" (dict[str, float]): Ajuste neto en pesos para cada departamento.
            - "rows" (list[tuple]): Tuplas con (etiqueta, valor_antes, delta, valor_después).
            - "residuo" (float): Monto residual de departamentos sin fila directa (Chocó).
    """
    print("\n[4] Vector de correccion por fila ML (antes -> despues):")
    orig_raw, remocion = vec["orig_raw"], sedes["remocion"]
    ml_keys = set(ml["keys"])
    delta = {k: 0.0 for k in ml_keys}

    # Suma del recaudo por origen atribuido a cada departamento
    unmapped = []
    for label, v in orig_raw.items():
        k = key_ml(label)
        if k in delta:
            delta[k] += float(v)
        else:
            unmapped.append(label)
    check({norm(u) for u in unmapped} == {"CHOCO"},
          "Unico origen sin fila ML: CHOCO (el archivo ML no trae CHOCO)",
          f"sin_fila={sorted({norm(u) for u in unmapped})}")
    residuo = float(sum(orig_raw[u] for u in unmapped))
    check(abs(residuo - PIN_RESIDUO_CHOCO) <= TOL_1,
          "Residuo CHOCO == 30.246,37 (OLIMPICA x CHOCO, gs_segmentacion_2027.csv)",
          money(residuo))
    check(abs(float(orig_raw.get("BOGOTA", 0.0)) - PIN_ORIGEN_BOGOTA) <= TOL_1,
          "Ancla: Bogota-origen (intermediacion corabastos, variante B) == +2.836.117.512,07 "
          "(ancla F2b '~ +$2.840M'; nota Fase 1a: '2.84B')",
          money(float(orig_raw.get("BOGOTA", 0.0))))

    # Deducción de la remoción proporcional en los departamentos sede
    for lbl, rem in remocion.items():
        k = key_ml(lbl)               # ANTIOQUIA / ATLANTICO / BOGOTA
        check(k in delta, f"La sede {lbl!r} tiene fila ML", k)
        delta[k] -= float(rem)

    # Compensación del residuo de Chocó en Bogotá D.C. para conservar la suma neta exacta ($1 peso de tolerancia)
    delta["BOGOTA"] += residuo

    # Anclas informativas del encargo Fase 2b (SIN assert): comparacion explicita
    print("\n    [ANCLAS F2b: derivado vs encargo]")
    print(f"      ANTIOQUIA sede    : {money(-remocion['ANTIOQUIA'])}  "
          f"(encargo '~ -$1.787.747.xxx' / '-$1.788M' -> el parentesis SI reproduce; "
          "los digitos '747' NO son reproducibles de los datos — ver reporte)")
    print(f"      ATLANTICO sede    : {money(-remocion['ATLANTICO'])}  "
          "(encargo '~ -$1.392.9xx.xxx' -> reproduce EXACTO)")
    print(f"      Bloque Cund. sede : {money(-(remocion['BOGOTA D.C'] - residuo))} en BOGOTA D.C. "
          f"+ {money(0.0)} en CUNDINAMARCA  (encargo '~ -$3.292M total' -> reproduce; "
          "split por sede CFH: las 6 cadenas estan en BOGOTA D.C.)")
    print(f"      Bogota-origen     : +{money(orig_raw.get('BOGOTA', 0.0))}  "
          "(encargo '~ +$2.840M' -> 2.836M; nota Fase 1a: '2.84B')")
    print(f"      Origen URABA      : +{money(orig_raw.get('URABA', 0.0))}  (a la fila URABA)")
    print(f"      Residuo CHOCO     : {money(residuo)} neutralizado en la sede BOGOTA D.C.")

    rows = []
    for label, k in zip(ml["labels"], ml["keys"]):
        antes = ml["antes"][k]
        d = delta[k]
        rows.append((label, antes, d, antes + d))
    return {"delta": delta, "rows": rows, "residuo": residuo}


# ── [5] Validaciones previas a la escritura ──────────────────────────────────

def validar_deltas(ml, deltas):
    r"""Valida que los ajustes cumplan con el balance de suma cero antes de escribir.

    Comprueba que la suma de todos los ajustes sea cero (tolerancia máxima de $1 peso
    por redondeo), que la suma de valores proyectados coincida exactamente con la original,
    y que ningún departamento quede con valor menor o igual a cero.

    Args:
        ml (dict): Datos originales del archivo de recaudo.
        deltas (dict): Ajustes y valores calculados resultantes.

    Raises:
        ValueError: Si la suma neta no es cero, si hay montos negativos o no se cubren
            las 28 filas departamentales esperadas.
    """
    print("\nVALIDACIONES DEL DELTA ML (antes de escribir; tolerancia +-$1):")
    delta, rows = deltas["delta"], deltas["rows"]
    suma = sum(delta.values())
    check(abs(suma) <= TOL_1,
          "Correccion cero-suma: suma de TODOS los deltas == 0 (total del universo ML conservado)",
          money(suma))
    suma_antes = float(ml["df"][ml["val_col"]].sum())
    suma_despues = sum(r[3] for r in rows)
    check(abs(suma_despues - suma_antes) <= TOL_1,
          "Suma de las 28 filas depto conservada (antes == despues)",
          f"{money(suma_antes)} vs {money(suma_despues)}")
    negativos = [r[0] for r in rows if r[3] <= 0]
    check(not negativos,
          "Ningun valor corregido <= 0 (el loader descarta filas con valor <= 0)",
          str(negativos))
    # Verificación de cobertura total de departamentos
    check(len(rows) == N_ML_FILAS, f"Tabla de deltas cubre las {N_ML_FILAS} filas", f"n={len(rows)}")


# ── [6] Backup y escritura ───────────────────────────────────────────────────

def crear_backup():
    r"""Crea una copia de seguridad con fecha y hora del archivo Excel original.

    Guarda una copia exacta en la carpeta de respaldos para permitir revertir
    cualquier cambio de forma segura antes de generar el nuevo archivo.

    Returns:
        Path: Ruta al archivo de copia de seguridad generado.

    Raises:
        ValueError: Si la copia de seguridad no se crea o su tamaño difiere del original.
    """
    print(f"\n[5] BACKUP de seguridad ANTES de escribir ({SRC.relative_to(REPO_ROOT)}):")
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = BACKUP_DIR / f"Proyeccion_recaudo_domicilio_2027_backup_{stamp}.xlsx"
    n = 1
    while backup.exists():
        # Manejo de sufijo secuencial si se genera más de un respaldo en el mismo segundo
        backup = BACKUP_DIR / f"Proyeccion_recaudo_domicilio_2027_backup_{stamp}_{n}.xlsx"
        n += 1
    shutil.copy2(SRC, backup)
    check(backup.exists() and backup.stat().st_size == SRC.stat().st_size,
          "Backup creado, mismo tamano que el original",
          f"{backup.name} ({backup.stat().st_size:,} bytes)")
    print(f"    Ruta del backup: {backup}")
    return backup


def escribir_archivo(ml, deltas):
    r"""Escribe el nuevo archivo Excel con las proyecciones de recaudo corregidas.

    Abre el archivo original en modo solo lectura mediante openpyxl, modifica
    exclusivamente la columna de valores para las filas departamentales y guarda
    el resultado en un archivo nuevo, conservando intacto el archivo fuente.

    Args:
        ml (dict): Datos y etiquetas del archivo original.
        deltas (dict): Ajustes calculados a aplicar.

    Raises:
        ValueError: Si alguna fila de la hoja no coincide con las etiquetas esperadas.
    """
    print(f"\n[6] Escritura del archivo NUEVO {DST.relative_to(REPO_ROOT)}:")
    if DST.exists():
        print("    el archivo ya existia -> se REEMPLAZA (re-ejecucion segura, idempotente)")
    # Modificación en memoria del libro Excel original sin alterar el archivo fuente en disco
    wb = openpyxl.load_workbook(SRC)
    check(wb.sheetnames == ["Hoja1"], "El workbook origen tiene una unica hoja 'Hoja1'",
          str(wb.sheetnames))
    ws = wb["Hoja1"]
    esperadas = dict(zip(ml["keys"], ml["labels"]))
    parcheadas, fila_total = {}, None
    for row in ws.iter_rows(min_row=2, max_col=2):
        c1, c2 = row[0], row[1]
        if c1.value is None and c2.value is None:
            continue
        label = str(c1.value)
        if "TOTAL" in label.upper():
            check(fila_total is None, "Solo una fila TOTAL en la hoja", label)
            fila_total = (c1, c2)
            continue
        k = key_ml(label)
        if k not in esperadas or k in parcheadas:
            raise ValueError(f"Fila inesperada o duplicada en la hoja: {label!r} (clave {k!r})")
        parcheadas[k] = c2
    check(len(parcheadas) == N_ML_FILAS, f"Las {N_ML_FILAS} filas depto fueron localizadas",
          f"n={len(parcheadas)}")
    check(fila_total is not None, "Fila TOTAL localizada")
    check(abs(float(fila_total[1].value) - ML_TOTAL_FILA) <= TOL_1,
          "Fila TOTAL de la hoja == valor conocido (drift guard openpyxl vs pandas)",
          money(float(fila_total[1].value)))

    # Se actualizan únicamente los valores numéricos; las etiquetas y totales permanecen idénticos
    for k, c2 in parcheadas.items():
        c2.value = float(ml["antes"][k] + deltas["delta"][k])
    wb.save(DST)
    wb.close()
    print(f"    {N_ML_FILAS} valores parcheados (solo columna 2); etiquetas y fila TOTAL intactas")
    print(f"    guardado COMO NUEVO ARCHIVO: {DST}")
    print(f"    el ORIGINAL {SRC.name} NO fue modificado (solo se leyo)")


# ── [7] Verificacion post-escritura ──────────────────────────────────────────

def verificar_postescritura(ml, deltas):
    r"""Verifica en disco el archivo generado y simula la carga del pipeline.

    Reabre el archivo recién guardado con pandas, valida que conserve los encabezados,
    las 28 filas departamentales, el valor de la fila TOTAL y la suma total (diferencia
    máxima de 1 centavo). Además, replica la lógica de carga de `_load_domicilio_projection`.

    Args:
        ml (dict): Datos originales previos a la corrección.
        deltas (dict): Ajustes teóricos aplicados.

    Raises:
        ValueError: Si los valores grabados difieren de lo esperado o la estructura
            se ve alterada.
    """
    print("\n[7] VERIFICACION POST-ESCRITURA (re-lectura desde disco):")
    raw = pd.read_excel(DST, header=0)
    check(list(raw.columns) == ["DEPARTAMENTO/SUBREGIÓN DOMICILIO RECAUDADOR",
                                "TOTAL RECAUDO PROYECTADO VIGENCIA 2027"],
          "El archivo nuevo mantiene los encabezados exactos", str(list(raw.columns)))
    depto_col, val_col = raw.columns[0], raw.columns[1]
    es_total = raw[depto_col].astype(str).str.upper().str.contains("TOTAL", na=False)
    deptos = raw[~es_total]
    check(deptos[depto_col].tolist() == ml["labels"],
          "Mismas 28 etiquetas, mismo orden, mismos acentos que el original",
          "")
    check(abs(float(raw.loc[es_total, val_col].iloc[0]) - ml["total_fila"]) <= TOL_1,
          "Fila TOTAL conservada tal cual (cero-suma)", money(float(raw.loc[es_total, val_col].iloc[0])))

    despues = {key_ml(l): float(v) for l, v in zip(deptos[depto_col], deptos[val_col])}
    for k, esperado in {k: ml["antes"][k] + v for k, v in deltas["delta"].items()}.items():
        check(abs(despues[k] - esperado) <= TOL_CENT,
              f"Valor corregido en {k} == esperado", f"{money(despues[k])} vs {money(esperado)}")
    check(all(v > 0 for v in despues.values()), "Todos los valores del archivo nuevo son > 0")
    check(abs(sum(despues.values()) - ml["suma_filas"]) <= TOL_1,
          "Suma de las filas depto conservada vs original",
          f"{money(sum(despues.values()))} vs {money(ml['suma_filas'])}")

    # Comprobación de que el archivo original no fue alterado durante el proceso
    raw_o = pd.read_excel(SRC, header=0)
    es_total_o = raw_o[raw_o.columns[0]].astype(str).str.upper().str.contains("TOTAL", na=False)
    deptos_o = raw_o[~es_total_o]
    check(deptos_o[raw_o.columns[0]].tolist() == ml["labels"], "El ORIGINAL conserva sus etiquetas")
    check(abs(float(deptos_o[raw_o.columns[1]].sum()) - ml["suma_filas"]) <= TOL_1,
          "El ORIGINAL sigue intacto (suma de filas igual a la primera lectura)",
          money(float(deptos_o[raw_o.columns[1]].sum())))

    # Simulación del método de carga real del pipeline (_load_domicilio_projection) sobre el nuevo archivo
    dept_cols = [c for c in raw.columns if "DEPARTAMENTO" in str(c).upper()
                 or "SUBREGIÓN" in str(c).upper() or "SUBREGION" in str(c).upper()]
    val_cols = [c for c in raw.columns if "RECAUDO" in str(c).upper()
                 and "PROYECTADO" in str(c).upper()]
    check(len(dept_cols) == 1 and len(val_cols) == 1,
          "El lector del pipeline encuentra sus columnas (DEPARTAMENTO/SUBREGIÓN + RECAUDO PROYECTADO)")
    d = raw[~raw[dept_cols[0]].astype(str).str.contains("TOTAL", case=False, na=False)].copy()
    d = d[d[val_cols[0]].notna() & (d[val_cols[0]] > 0)]
    d["Depto_Clean"] = d[dept_cols[0]].apply(_normalize_domicilio_depto)
    cargado = d.groupby("Depto_Clean")[val_cols[0]].sum()
    check(len(d) == N_ML_FILAS, "El lector carga las 28 filas depto (fila TOTAL descartada)", f"n={len(d)}")
    check(len(cargado) == N_ML_FILAS, "El lector produce 28 claves (BOGOTA y URABA quedan como claves propias)",
          f"n={len(cargado)}")
    check(abs(float(cargado.sum()) - ml["suma_filas"]) <= TOL_1,
          "El lector cierra la suma del universo", money(float(cargado.sum())))
    print("    [lectura del pipeline sobre el archivo nuevo]")
    for k in ("ANTIOQUIA", "URABA", "BOGOTA", "CUNDINAMARCA", "ATLANTICO"):
        print(f"      {k:12s} Recaudo_Domicilio_2027 = {money(float(cargado.get(k, 0.0)))}")
    print("      (en build_ml_dataset, src/wrangling.py, URABA se consolida en ANTIOQUIA y")
    print("       BOGOTA en CUNDINAMARCA ANTES de calcular sF = max(0, Origen - Domicilio))")
    ant_mas_uraba = float(cargado.get("ANTIOQUIA", 0.0)) + float(cargado.get("URABA", 0.0))
    print(f"      ANTIOQUIA consolidada (ANT + URABA) = {money(ant_mas_uraba)}")


# ── [8] Resumen, notas y rollback ────────────────────────────────────────────

def imprimir_resumen(deltas):
    r"""Imprime en consola la tabla comparativa con los valores antes y después del ajuste.

    Args:
        deltas (dict): Diccionario con las filas comparativas y deltas por departamento.
    """
    print("\n" + "=" * 112)
    print("RESUMEN ANTES/DESPUES (fila, antes, delta, despues):")
    print(f"  {'FILA':24s} {'ANTES':>18s} {'DELTA':>18s} {'DESPUES':>18s}")
    for label, antes, d, despues in deltas["rows"]:
        marca = "" if abs(d) <= 0.005 else "  <-- corregida"
        print(f"  {label:24s} {money(antes):>18s} {money(d):>18s} {money(despues):>18s}{marca}")
    suma_d = sum(r[2] for r in deltas["rows"])
    print(f"  {'SUMA DELTAS':24s} {'':>18s} {suma_d:>+18,.2f}")
    print("=" * 112)


def imprimir_notas():
    r"""Imprime notas técnicas y aclaraciones sobre condiciones preexistentes en los datos."""
    print("\nNOTAS DE CALIDAD DE DATOS (condiciones preexistentes, NO corregidas):")
    print("  - La fila TOTAL del archivo ML ($65.666.527.207,99) no coincide con la suma")
    print("    de las 28 filas depto ($65.822.311.679,52; brecha $155.784.471,53). Es una")
    print("    condicion del archivo original; este script la respeta (identidad estructural)")
    print("    y el loader del pipeline descarta la fila TOTAL.")
    print("  - El origen atribuido a CHOCO ($30.246,37) no tiene fila en el universo ML;")
    print("    se neutralizo en la remocion de la sede BOGOTA D.C. (decision documentada,")
    print("    ver docstring) para conservar el total.")
    print("  - Anclas del encargo F2b: ATLANTICO reproduce EXACTO; el parentesis de")
    print("    ANTIOQUIA ('-$1.788M') reproduce; los digitos '1.787.747.xxx' del encargo NO")
    print("    son reproducibles de los datos (derivado: -1.787.925.411,89). Bogota-origen")
    print("    2.836M vs '≈ +$2.840M' (3 cifras significativas).")
    print("  - 2026-2027 son PROYECCION en las matrices GS (no efectivo), heredado de la Fase 1a.")


def imprimir_siguiente_paso():
    r"""Imprime instrucciones sobre cómo apuntar el cargador de datos al nuevo archivo."""
    print("\nSIGUIENTE PASO (SEPARADO — este script NO lo hace): repoint del loader")
    print("  Archivo   : src/config.py")
    print("  Constante : PROYECCION_DOMICILIO_PATH")
    print("  Valor act.: DATA_DIR / 'Proyeccion_recaudo_domicilio_2027.xlsx'")
    print(f"  Valor prop.: DATA_DIR / '{DST.name}'")
    print("  Consumidor: src/data_loader.py, funcion _load_domicilio_projection")
    print("  Mientras no se repunte, el pipeline sigue leyendo el archivo original y el")
    print("  modelo ML no cambia en nada (el archivo nuevo es solo una copia adicional).")
    print("  Rollback del repoint: devolver la constante al valor actual.")


def imprimir_rollback(backup):
    r"""Imprime las instrucciones de reversión de cambios en caso de ser necesario.

    Args:
        backup (Path): Ruta al archivo de copia de seguridad creado.
    """
    print("\nROLLBACK (3 niveles, del mas leve al mas grave):")
    print(f"  1. Solo el archivo nuevo: ELIMINAR {DST.name} de data\\.")
    print(f"     (El original {SRC.name} nunca fue modificado por este script.)")
    print(f"  2. Original: restaurar el backup de este run si alguien lo edito a mano (PowerShell):")
    print(f"        Copy-Item -LiteralPath \"{backup}\" -Destination \"{SRC}\" -Force")
    print(f"  3. Loader: si el paso posterior ya repunto PROYECCION_DOMICILIO_PATH (src/config.py)")
    print(f"     a '{DST.name}', devolverla a '{SRC.name}'. Mientras eso no ocurra, el pipeline")
    print("     sigue leyendo el archivo original y el modelo no cambia en nada.")


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    r"""Ejecuta el flujo completo de propagación de la corrección al archivo de recaudo.

    Carga los datos originales, calcula los ajustes de Grandes Superficies según la
    Variante B, valida la consistencia matemática, genera el respaldo y escribe el
    nuevo archivo Excel verificado para el modelo de Machine Learning.
    """
    print("=" * 112)
    print("FASE 2b PASO 1 — APLICAR CORRECCION GS (VARIANTE B) AL UNIVERSO DOMICILIO DEL ML")
    print(f"Archivo NUEVO: '{DST.name}' (copia corregida de '{SRC.name}')")
    print("(mismo vector variante B de la Fase 1a/2a; el archivo original NO se toca;")
    print(" el loader NO se repunta en este paso)")
    print("=" * 112)

    ml = cargar_ml()
    vec = cargar_vector()
    sedes = cargar_sedes_cfh(vec["ratio_B"], vec["corr"])
    deltas = construir_deltas(ml, vec, sedes)
    validar_deltas(ml, deltas)
    imprimir_resumen(deltas)

    backup = crear_backup()                  # solo si TODO lo anterior paso
    escribir_archivo(ml, deltas)
    verificar_postescritura(ml, deltas)
    imprimir_notas()
    imprimir_siguiente_paso()
    imprimir_rollback(backup)

    print("\n" + "=" * 112)
    print(f"[OK] Archivo corregido escrito en: {DST}")
    print(f"[OK] Backup del original en: {backup}")
    print(f"[OK] El original {SRC.name} y el resto del repo quedaron intactos.")
    print("=" * 112)


if __name__ == "__main__":
    try:
        main()
    except PermissionError as e:
        print(f"\nERROR: no se pudo escribir {DST.name} "
              f"(¿abierto o bloqueado en Excel?): {e}")
        print("Cierre el archivo en Excel y vuelva a ejecutar: "
              "python scripts\\aplicar_correccion_gs_ml.py")
        print("No quedo ningun estado parcial: el archivo original no fue modificado "
              "en este intento")
        print("(si llego a crearse, el backup de data\\backups es solo una copia y no "
              "hace dano).")
        sys.exit(1)
