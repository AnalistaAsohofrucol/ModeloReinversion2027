# -*- coding: utf-8 -*-
r"""Fase 3c: Propagación de la corrección Variante C al archivo de domicilio ML.

Transforma el archivo de proyección de recaudo por domicilio de la Variante B
(data/Proyeccion_recaudo_domicilio_GS_B_2027.xlsx) en una copia corregida bajo
la Variante C (data/Proyeccion_recaudo_domicilio_GS_C_2027.xlsx).

Bajo la Variante C, el recaudo atribuible a Bogotá D.C. ($2.836.117.512,07)
se descuenta de la fila de BOGOTA D.C. y se redistribuye hacia los departamentos
de origen según los porcentajes de abastecimiento SIPSA (validados en la Fase 3a).

Para detalles metodológicos y formulación matemática completa, consultar:
docs/scripts/metodologia_variante_c_gs_sipsa.md

Aspectos clave de la transformación:
  1. Adaptación a las 28 filas del archivo ML:
     Los porcentajes SIPSA de la Fase 3a cubren los 27 departamentos del modelo.
     El archivo de entrada ML cuenta con 28 filas (25 departamentos compartidos,
     BOGOTA D.C., URABA y SAN ANDRES), sin filas para Chocó ni Guaviare. Por lo
     tanto, las participaciones de Chocó y Guaviare se excluyen y se
     redistribuyen proporcionalmente entre los 25 departamentos presentes,
     garantizando una compensación exacta (suma cero con margen de máximo $1
     peso por redondeo).
  2. Integridad de los datos:
     El archivo base (GS_B) se abre en modo de solo lectura y se valida mediante
     hash SHA-256 antes y después del proceso. La fila TOTAL no se modifica,
     conservando la brecha histórica preexistente.
  3. Ejecución independiente:
     Este script genera el archivo nuevo sin modificar la configuración del
     pipeline (src/config.py). La actualización de la ruta y reentrenamiento
     del modelo corresponden a un paso posterior independiente.

Uso:
    python scripts/aplicar_correccion_gs_ml_c.py
"""

import hashlib
import sys
import unicodedata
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

# ── Constantes de validación (tolerancias) ────────────────────────────────────
TOL_1 = 1.0            # Tolerancia de máximo $1 peso por redondeo (COP)
TOL_CENT = 0.01        # Tolerancia de centavos para relectura
TOL_SHARE = 1e-9       # Tolerancia para suma de participaciones (shares)
TOL_PARIDAD = 0.005    # Tolerancia para verificar filas sin cambio

# Valores de referencia para verificación:
#   - Fase 3a validada (54 checks PASS en scripts/analisis_gs_sipsa_2027.py):
#     partes del recaudo Bogotá-origen 2027 por grupo y su total.
#   - Fase 2b (salida de scripts/aplicar_correccion_gs_ml.py): valores conocidos
#     del archivo GS_B (fila TOTAL, suma de filas y fila BOGOTA D.C.).
BOG_F = 1_702_442_288.96            # Parte de frutas de Bogotá-origen 2027 (Fase 3a)
BOG_H = 1_060_254_122.09            # Parte de hortalizas de Bogotá-origen 2027 (Fase 3a)
BOG_OTROS = 73_421_101.01           # Parte de otros productos de Bogotá-origen 2027 (Fase 3a)
BOG_TOTAL = 2_836_117_512.07        # Total Bogotá-origen (= BogF + BogH + BogOtros)
GS_B_TOTAL_FILA = 65_666_527_207.99   # Fila TOTAL en archivo GS_B
GS_B_SUMA_FILAS = 65_822_311_679.52  # Suma de las 28 filas de departamentos en GS_B
GS_B_FILA_BOGOTA = 14_079_074_674.37  # Fila BOGOTA D.C. en GS_B
N_ML_FILAS = 28                     # 28 filas de departamentos del archivo ML

# ── Rutas ─────────────────────────────────────────────────────────────────────
DATA_DIR = REPO_ROOT / "data"
SRC = DATA_DIR / "Proyeccion_recaudo_domicilio_GS_B_2027.xlsx"    # Archivo base (Fase 2b)
DST = DATA_DIR / "Proyeccion_recaudo_domicilio_GS_C_2027.xlsx"    # Archivo nuevo generado
CSV_SHARES = DATA_DIR / "results" / "analisis_gs" / "gs_sipsa_bogota_shares.csv"
CSV_CORR_B = DATA_DIR / "results" / "analisis_gs" / "gs_correccion_2027.csv"
CSV_CORR_C = DATA_DIR / "results" / "analisis_gs" / "gs_correccion_2027_GS_C.csv"

# Columnas requeridas
COLS_SHARES = ["Grupo", "Departamento", "ton_2024", "ton_2025", "ton_promedio", "share"]

# Grupos SIPSA (etiquetas del CSV de la Fase 3a, comparadas sin acentos)
SLICE_H = "VERDURAS Y HORTALIZAS"      # Corresponde a BogH
SLICE_F = "FRUTA + PLATANO"            # Corresponde a BogF (plátano agrupado con frutas)
SLICE_AGGR = "AGREGADO (F+H)"         # Corresponde a BogOtros (participación agregada F+H)
SLICES = {SLICE_F: BOG_F, SLICE_H: BOG_H, SLICE_AGGR: BOG_OTROS}


# ── Helpers ──────────────────────────────────────────────────────────────────

def strip_accents(text):
    r"""Elimina tildes y caracteres diacríticos de una cadena de texto.

    Args:
        text (Any): Texto o valor a normalizar.

    Returns:
        str: Cadena de texto resultante sin acentos ni tildes.
    """
    s = unicodedata.normalize("NFD", str(text))
    return "".join(c for c in s if not unicodedata.combining(c))


def norm(text):
    r"""Normaliza un texto a mayúsculas, sin espacios sobrantes ni acentos.

    Args:
        text (Any): Texto a normalizar.

    Returns:
        str: Cadena en mayúsculas, limpia y sin acentos.
    """
    return strip_accents(text).upper().strip()


def canon(raw):
    r"""Genera la clave canónica para comparar departamentos en tablas SIPSA y piso legal.

    Aplica limpieza estándar de departamentos y elimina acentos (incluyendo
    la conversión de 'Ñ' a 'N') para unificar nombres entre distintas fuentes.

    Args:
        raw (str): Nombre del departamento tal como aparece en el archivo fuente.

    Returns:
        str: Clave canónica normalizada.
    """
    return strip_accents(clean_depto_name(raw))


def key_ml(raw):
    r"""Genera la clave canónica de fila para el archivo de entrada del modelo ML.

    Aplica limpieza y remueve acentos sin consolidar BOGOTA D.C. ni URABA,
    ya que en el archivo Excel son filas independientes que el pipeline
    consolida en etapas posteriores.

    Args:
        raw (str): Nombre de la fila en el archivo de proyección.

    Returns:
        str: Clave canónica de la fila.
    """
    return strip_accents(clean_depto_name(raw))


def money(x):
    r"""Formatea un número como monto monetario con dos decimales y separador de miles.

    Args:
        x (float): Monto numérico a formatear.

    Returns:
        str: Cadena con formato numérico (ej. '1,234,567.89').
    """
    return f"{x:,.2f}"


def check(cond, label, detail=""):
    r"""Verifica una condición crítica e interrumpe la ejecución si no se cumple.

    Implementa una estrategia estricta de validación (fail-closed): si la
    condición es falsa, lanza una excepción inmediatamente.

    Args:
        cond (bool): Condición que debe cumplirse obligatoriamente.
        label (str): Descripción legible de la regla evaluada.
        detail (str, optional): Detalle cuantitativo o contexto adicional. Defaults to "".

    Raises:
        ValueError: Si la condición evaluada es falsa.
    """
    status = "PASS" if cond else "FAIL"
    print(f"  [{status}] {label}" + (f"  ->  {detail}" if detail else ""))
    if not cond:
        raise ValueError(f"VALIDACION FALLIDA: {label}  ->  {detail}")


def sha256(path):
    r"""Calcula el hash criptográfico SHA-256 de un archivo en disco.

    Args:
        path (Path | str): Ruta del archivo a evaluar.

    Returns:
        str: Hash SHA-256 en representación hexadecimal.
    """
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


# ── [1] Carga del SRC (GS_B, salida Fase 2b) — SOLO lectura ─────────────────

def cargar_src():
    r"""Carga el archivo base de proyección de domicilio ML y valida sus totales de control.

    Lee en modo de solo lectura el archivo generado en la Variante B,
    comprueba la presencia de las 28 filas de departamentos y valida que los
    totales coincidan con los valores de referencia (con margen de máximo
    $1 peso por redondeo).

    Returns:
        dict: Diccionario con la siguiente información:
            - 'df': DataFrame con las filas de departamentos.
            - 'depto_col': Nombre de la columna de departamento.
            - 'val_col': Nombre de la columna de recaudo proyectado.
            - 'labels': Lista con los nombres originales de cada fila.
            - 'keys': Lista de claves canónicas normalizadas.
            - 'antes': Diccionario mapeando clave canónica al valor original.
            - 'suma_filas': Suma numérica de las 28 filas de departamentos.
            - 'total_fila': Valor numérico registrado en la fila TOTAL.
            - 'gap': Diferencia preexistente entre fila TOTAL y suma de filas.

    Raises:
        ValueError: Si el archivo no existe o alguna validación de control falla.
    """
    print(f"\n[1] Universo ML variante B (solo lectura): {SRC.relative_to(REPO_ROOT)}")
    if not SRC.exists():
        raise ValueError(f"No existe {SRC}; ejecute primero la Fase 2b: "
                         "python scripts\\aplicar_correccion_gs_ml.py")
    xl = pd.ExcelFile(SRC)
    check(xl.sheet_names == ["Hoja1"], "El archivo GS_B tiene una unica hoja 'Hoja1'",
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
          "+ BOGOTA D.C. + URABA + SAN ANDRES)", f"n={len(deptos)}")
    check(deptos[val_col].notna().all() and (deptos[val_col] > 0).all(),
          "Todas las filas depto tienen valor > 0")

    deptos["_key"] = deptos[depto_col].map(key_ml)
    check(not (deptos["_key"] == "").any(), "Ninguna etiqueta depto vacia o invalida")
    check(not deptos["_key"].duplicated().any(), "Etiquetas depto sin duplicados (tras normalizar)",
          str(sorted(deptos.loc[deptos['_key'].duplicated(keep=False), depto_col].tolist())))

    total_fila = float(totales.iloc[0][val_col])
    suma_filas = float(deptos[val_col].sum())
    antes = {k: float(v) for k, v in zip(deptos["_key"], deptos[val_col])}
    check(abs(total_fila - GS_B_TOTAL_FILA) <= TOL_1,
          "Drift guard: fila TOTAL del GS_B == valor conocido de la Fase 2b",
          f"total={money(total_fila)} vs {money(GS_B_TOTAL_FILA)}")
    check(abs(suma_filas - GS_B_SUMA_FILAS) <= TOL_1,
          "Drift guard: suma de las 28 filas depto == valor conocido de la Fase 2b",
          f"suma={money(suma_filas)} vs {money(GS_B_SUMA_FILAS)}")
    check(abs(antes.get("BOGOTA", 0.0) - GS_B_FILA_BOGOTA) <= TOL_1,
          "Drift guard: fila BOGOTA D.C. == valor conocido del GS_B "
          "(distingue el GS_B del original: la 2b le resto la remocion sede "
          "y le sumo el Bogota-origen + residuo CHOCO)",
          f"BOGOTA={money(antes.get('BOGOTA', 0.0))} vs {money(GS_B_FILA_BOGOTA)}")
    check(antes.get("BOGOTA", 0.0) > BOG_TOTAL,
          "La fila BOGOTA D.C. contiene el Bogota-origen que debe ceder",
          f"BOGOTA={money(antes.get('BOGOTA', 0.0))} > Bogota-origen={money(BOG_TOTAL)}")
    gap = total_fila - suma_filas
    print(f"    suma de las {N_ML_FILAS} filas depto = {money(suma_filas)}")
    print(f"    fila TOTAL = {money(total_fila)} (brecha preexistente fila TOTAL vs suma: "
          f"{money(gap)} — condicion del archivo original heredada del GS_B, "
          "NO se toca; el loader descarta la fila TOTAL)")
    return {"df": deptos, "depto_col": depto_col, "val_col": val_col,
            "labels": deptos[depto_col].tolist(), "keys": deptos["_key"].tolist(),
            "antes": antes, "suma_filas": suma_filas, "total_fila": total_fila,
            "gap": gap}


# ── [2] Shares SIPSA del mercado de Bogota (Fase 3a) ─────────────────────────

def cargar_shares():
    r"""Carga y valida los porcentajes de abastecimiento SIPSA para el mercado de Bogotá.

    Lee el archivo de participaciones de abastecimiento por grupo de productos
    (hortalizas, frutas y agregado), comprobando que los porcentajes sumen
    exactamente 1.0 (tolerancia de 1e-9) en los 27 departamentos del modelo.

    Returns:
        dict: Diccionario con la estructura:
            - 'slices': Diccionario por grupo con el mapa {departamento: share}.
            - 'dest_keys': Lista ordenada de los 27 departamentos del modelo.

    Raises:
        ValueError: Si el archivo no existe o las participaciones no suman 1.0.
    """
    print(f"\n[2] Shares SIPSA validados por la Fase 3a: {CSV_SHARES.relative_to(REPO_ROOT)}")
    if not CSV_SHARES.exists():
        raise ValueError(f"No existe {CSV_SHARES}; ejecute primero la Fase 3a: "
                         "python scripts\\analisis_gs_sipsa_2027.py")
    df = pd.read_csv(CSV_SHARES, encoding="utf-8-sig")
    check(list(df.columns) == COLS_SHARES, "Encabezados exactos del CSV de shares",
          str(list(df.columns)))
    df["_grupo"] = df["Grupo"].map(norm)
    df["_key"] = df["Departamento"].map(canon)

    grupos = sorted(df["_grupo"].unique())
    check(grupos == sorted(norm(s) for s in SLICES),
          "Exactamente los 3 slices esperados (H / F+PLATANO / agregado F+H)",
          f"grupos={grupos}")

    slices, dest_sets = {}, []
    for etiqueta in (SLICE_H, SLICE_F, SLICE_AGGR):
        sub = df[df["_grupo"] == norm(etiqueta)]
        check(len(sub) == 28, f"Slice {etiqueta}: 27 filas depto + 1 fila TOTAL",
              f"n={len(sub)}")
        tot = sub[sub["_key"] == ""]
        dest = sub[sub["_key"] != ""]
        check(len(tot) == 1 and len(dest) == 27,
              f"Slice {etiqueta}: exactamente 1 fila TOTAL y 27 destinos",
              f"TOTAL={len(tot)}, destinos={len(dest)}")
        check(not dest["_key"].duplicated().any(),
              f"Slice {etiqueta}: destinos sin duplicados (tras canon)")
        s = float(dest["share"].sum())
        check(abs(s - 1.0) <= TOL_SHARE, f"Slice {etiqueta}: shares de los 27 destinos suman 1",
              f"suma={s:.12f}")
        s_tot = float(tot.iloc[0]["share"])
        check(abs(s_tot - s) <= TOL_SHARE, f"Slice {etiqueta}: fila TOTAL del CSV == suma de destinos",
              f"{s_tot:.12f} vs {s:.12f}")
        ton = float(dest["ton_promedio"].sum())
        check(abs(ton - float(tot.iloc[0]["ton_promedio"])) <= 0.1,
              f"Slice {etiqueta}: ton_promedio de la fila TOTAL == suma de destinos",
              f"{ton:,.1f} vs {float(tot.iloc[0]['ton_promedio']):,.1f}")
        slices[etiqueta] = {str(k): float(v) for k, v in zip(dest["_key"], dest["share"])}
        dest_sets.append(set(slices[etiqueta]))

    check(len(set().union(*dest_sets)) == 27 and all(d == dest_sets[0] for d in dest_sets),
          "Los 3 slices comparten el MISMO universo de 27 destinos (universo del piso, t5 C7)")
    print(f"    3 slices x 27 destinos; slices: BogF={money(BOG_F)} / BogH={money(BOG_H)} "
          f"/ BogOtros={money(BOG_OTROS)} (anclas Fase 3a)")
    return {"slices": slices, "dest_keys": sorted(dest_sets[0])}


# ── [3] Renormalizacion por destinos sin fila ML ──────────────────────────────

def construir_renormalizacion(ml, sh):
    r"""Calcula la renormalización de porcentajes SIPSA sobre las filas del archivo ML.

    Los porcentajes SIPSA contemplan los 27 departamentos del modelo, mientras que
    el archivo de entrada ML cuenta con 28 filas (25 departamentos compartidos,
    BOGOTA D.C., URABA y SAN ANDRES), careciendo de filas para Chocó y Guaviare.
    Esta función excluye las participaciones de Chocó y Guaviare y redistribuye
    su peso proporcionalmente entre los 25 departamentos presentes con fila,
    garantizando que cada grupo mantenga una suma de participaciones igual a 1.0.

    Args:
        ml (dict): Datos del archivo base ML cargados por cargar_src.
        sh (dict): Participaciones SIPSA obtenidas por cargar_shares.

    Returns:
        dict: Diccionario con las siguientes claves:
            - 'renorm': Diccionario por grupo con las participaciones ajustadas.
            - 'missing': Departamentos del modelo sin fila en el archivo ML.
            - 'extra': Filas del archivo ML sin asignación de share SIPSA.
            - 'reporte': Métricas detalladas del factor de ajuste y montos reasignados.
            - 'total_excluido': Monto total reasignado por la renormalización.
    """
    print("\n[3] Renormalizacion del universo ML (destinos SIPSA sin fila en el archivo):")
    ml_keys = set(ml["keys"])
    dest_keys = set(sh["dest_keys"])
    missing = sorted(dest_keys - ml_keys)
    extra = sorted(ml_keys - dest_keys)
    check(missing == ["CHOCO", "GUAVIARE"],
          "Destinos de shares SIN fila ML == {CHOCO, GUAVIARE} "
          "(verificado contra el archivo real GS_B: el universo ML trae 25 compartidas "
          "+ BOGOTA D.C. + URABA + SAN ANDRES; CHOCO y GUAVIARE no tienen fila propia)",
          f"sin_fila={missing}")
    check(extra == ["BOGOTA", "SAN ANDRES", "URABA"],
          "Filas ML sin destino de shares == {BOGOTA, SAN ANDRES, URABA} "
          "(BOGOTA es la fila que CEDE el Bogota-origen; URABA y SAN ANDRES "
          "no reciben share SIPSA: quedan intactas)",
          f"solo_ml={extra}")

    renorm, reporte = {}, {}
    for etiqueta, monto in SLICES.items():
        shares = sh["slices"][etiqueta]
        excl_crudo = sum(shares[d] for d in missing)
        suma_presentes = sum(shares[d] for d in shares if d not in missing)
        check(suma_presentes > 0, f"Slice {etiqueta}: queda share tras excluir {missing}")
        factor = 1.0 / suma_presentes
        renorm[etiqueta] = {d: v * factor for d, v in shares.items() if d not in missing}
        s = sum(renorm[etiqueta].values())
        check(abs(s - 1.0) <= TOL_SHARE,
              f"Slice {etiqueta}: shares RENORMALIZADOS suman 1 (+-1e-9)",
              f"suma={s:.12f}")
        reporte[etiqueta] = {
            "excl_crudo": excl_crudo, "suma_presentes": suma_presentes,
            "factor": factor, "monto": monto,
            "monto_excluido": monto * (1.0 - suma_presentes),
        }

    print("    [DESTINOS EXCLUIDOS del universo ML y renormalizados]")
    for d in missing:
        partes = "  ".join(f"share_{e}={sh['slices'][e].get(d, 0.0):.12f}" for e in SLICES)
        print(f"      {d:10s} {partes}")
    print("    [AJUSTE POR SLICE (renormalizacion sobre los 25 destinos con fila ML)]")
    for etiqueta, r in reporte.items():
        print(f"      {etiqueta:22s} share excluido={r['excl_crudo']:.12f} "
              f"(suma presentes={r['suma_presentes']:.12f}) -> factor x{r['factor']:.12f} "
              f"-> monto excluido y redistribuido: {money(r['monto_excluido'])} "
              f"de {money(r['monto'])}")
    total_excluido = sum(r["monto_excluido"] for r in reporte.values())
    print(f"      TOTAL redistribuido por renormalizacion: {money(total_excluido)} "
          "(se reparte entre los 25 destinos con fila ML, proporcional a su share crudo)")
    return {"renorm": renorm, "missing": missing, "extra": extra, "reporte": reporte,
            "total_excluido": total_excluido}


# ── [4] Delta por fila ML ────────────────────────────────────────────────────

def construir_deltas(ml, sh, ren):
    r"""Calcula el vector de ajustes (deltas) para cada fila del archivo ML.

    Determina el monto que cede BOGOTA D.C. ($2.836.117.512,07) y la porción
    adicional que recibe cada uno de los 25 departamentos receptores según
    las participaciones SIPSA renormalizadas.

    Args:
        ml (dict): Datos del archivo base ML.
        sh (dict): Participaciones SIPSA originales.
        ren (dict): Participaciones SIPSA renormalizadas.

    Returns:
        dict: Diccionario con:
            - 'delta': Diccionario {clave_fila: monto_delta}.
            - 'rows': Lista de tuplas (etiqueta_original, valor_antes, delta, valor_despues).
    """
    print("\n[4] Vector de correccion por fila ML (variante B -> variante C):")
    sh_f = sh["slices"][SLICE_F]
    rn_f = ren["renorm"][SLICE_F]
    rn_h = ren["renorm"][SLICE_H]
    rn_a = ren["renorm"][SLICE_AGGR]
    delta = {k: 0.0 for k in ml["keys"]}
    delta["BOGOTA"] = -BOG_TOTAL
    for d in (sh_f.keys() & set(ml["keys"])):
        delta[d] = (rn_f[d] * BOG_F + rn_h[d] * BOG_H + rn_a[d] * BOG_OTROS)
    rows = []
    for label, k in zip(ml["labels"], ml["keys"]):
        antes = ml["antes"][k]
        d = delta[k]
        rows.append((label, antes, d, antes + d))
    return {"delta": delta, "rows": rows}


# ── [5] Validaciones del delta (antes de escribir) ───────────────────────────

def validar_deltas(ml, ren, deltas):
    r"""Valida exhaustivamente los deltas antes de proceder con la escritura del archivo.

    Verifica que la redistribución sea de suma cero (máximo $1 peso de diferencia
    por redondeo), que el valor de Bogotá ceda exactamente el monto recaudado,
    que ninguna fila resulte en valores negativos o en cero, y clasifica las filas
    según presenten cambios o se mantengan idénticas.

    Args:
        ml (dict): Datos del archivo base ML.
        ren (dict): Datos y factores de renormalización.
        deltas (dict): Ajustes calculados por fila.

    Returns:
        dict: Clasificación de filas con las claves:
            - 'cambiadas': Lista de claves de filas modificadas.
            - 'intactas': Lista de claves de filas sin cambios.
            - 'receptores': Lista de departamentos que reciben asignación positiva.

    Raises:
        ValueError: Si falla alguna tolerancia o regla de consistencia contable.
    """
    print("\nVALIDACIONES DEL DELTA ML (antes de escribir; tolerancia +-$1):")
    delta, rows = deltas["delta"], deltas["rows"]

    # Reconciliación del recaudo de Bogotá por grupo de productos
    check(abs(delta["BOGOTA"] + BOG_TOTAL) <= TOL_1,
          "La fila BOGOTA D.C. cede EXACTAMENTE el Bogota-origen",
          f"delta={money(delta['BOGOTA'])} vs -{money(BOG_TOTAL)}")
    print("    [RECONCILIACION BOGOTA-ORIGEN por slice]")
    distribuido_total = 0.0
    for etiqueta, monto in SLICES.items():
        dist = sum(ren["renorm"][etiqueta].values()) * monto
        check(abs(dist - monto) <= TOL_1,
              f"Slice {etiqueta}: monto distribuido == monto del slice",
              f"distribuido={money(dist)} vs slice={money(monto)}")
        print(f"      {etiqueta:22s} distribuido={money(dist)} == slice {money(monto)}")
        distribuido_total += dist
    check(abs(distribuido_total - BOG_TOTAL) <= TOL_1,
          "Reconciliacion total: BogF + BogH + BogOtros distribuidos == Bogota-origen cedido",
          f"distribuido={money(distribuido_total)} vs cedido={money(BOG_TOTAL)}")
    check(abs((BOG_F + BOG_H + BOG_OTROS) - BOG_TOTAL) <= TOL_1,
          "Ancla Fase 3a: BogF + BogH + BogOtros == Bogota-origen total",
          f"{money(BOG_F + BOG_H + BOG_OTROS)} vs {money(BOG_TOTAL)}")

    # Verificación de suma cero en los ajustes del archivo
    suma = sum(delta.values())
    check(abs(suma) <= TOL_1,
          "Correccion cero-suma: suma de TODOS los deltas == 0 "
          "(total del universo ML conservado)", money(suma))
    suma_despues = sum(r[3] for r in rows)
    check(abs(suma_despues - ml["suma_filas"]) <= TOL_1,
          "Suma de las 28 filas depto conservada (antes == despues)",
          f"{money(ml['suma_filas'])} vs {money(suma_despues)}")
    residuo = suma  # Residuo flotante por redondeo (máximo $1 peso)
    check(abs(ml["total_fila"] - suma_despues - ml["gap"]) <= TOL_1,
          "Brecha preexistente fila TOTAL vs suma conservada como en SRC "
          "(identidad estructural; a nivel de centavo: el residuo flotante de "
          "la correccion, ver NOTAS)",
          f"gap despues={money(ml['total_fila'] - suma_despues)} vs "
          f"gap antes={money(ml['gap'])} (residuo={residuo:+.2f})")
    print(f"    NOTA: residuo flotante de la correccion cero-suma = {residuo:+.2f} "
          "(centavos): las anclas de la Fase 3a vienen redondeadas a 2 decimales "
          "(BogF ,96 + BogH ,09 + BogOtros ,01 muestra ,06; el total ancla ,07 "
          "es el redondeo del flotante real ~,065). Dentro de la tolerancia +-$1 "
          "de la correccion (la misma que uso la Fase 3a para reconciliar "
          "segmentacion vs detalle).")

    # Verificación de saldos positivos
    negativos = [r[0] for r in rows if r[3] <= 0]
    check(not negativos,
          "Ningun valor corregido <= 0 (el loader descarta filas con valor <= 0)",
          str(negativos))
    check(ml["antes"]["BOGOTA"] + delta["BOGOTA"] > 0,
          "La fila BOGOTA D.C. tras ceder el Bogota-origen sigue > 0",
          money(ml["antes"]["BOGOTA"] + delta["BOGOTA"]))
    check(len(rows) == N_ML_FILAS, f"Tabla de deltas cubre las {N_ML_FILAS} filas",
          f"n={len(rows)}")

    # Conteo de filas modificadas e intactas
    cambiadas = [k for k in ml["keys"] if abs(delta[k]) > TOL_PARIDAD]
    intactas = [k for k in ml["keys"] if abs(delta[k]) <= TOL_PARIDAD]
    receptores = [k for k in cambiadas if k != "BOGOTA"]
    print(f"    filas que cambian : {len(cambiadas)} = BOGOTA (cede) + {len(receptores)} receptores")
    print(f"    filas intactas    : {intactas} (URABA y SAN ANDRES: sin share SIPSA)")
    return {"cambiadas": cambiadas, "intactas": intactas, "receptores": receptores}


# ── [6] Ancla contra la redistribucion VALIDADA de la Fase 3a ────────────────

def anclar_fase_3a(ml, sh, ren, deltas, paridad):
    r"""Compara los deltas contra los resultados de la Fase 3a en el piso legal.

    Verifica que la fórmula de distribución aplicada coincida exactamente con
    la distribución del piso legal para los 27 departamentos del modelo
    (tolerancia de $1 peso por redondeo). Además, documenta de forma explícita
    las discrepancias resultantes de la renormalización de Chocó y Guaviare.

    Para el sustento metodológico de esta comparación, consultar:
    docs/scripts/metodologia_variante_c_gs_sipsa.md

    Args:
        ml (dict): Datos del archivo base ML.
        sh (dict): Participaciones SIPSA originales.
        ren (dict): Estructura de renormalización.
        deltas (dict): Ajustes calculados por fila.
        paridad (dict): Clasificación de filas modificadas e intactas.

    Returns:
        dict: Diccionario con los vectores del piso:
            - 'dist_piso': Diferencia neta por departamento en el piso legal.
            - 'dist_pos': Monto positivo recibido por cada departamento de destino.

    Raises:
        ValueError: Si los archivos CSV no existen o la diferencia supera $1 peso.
    """
    print(f"\n[6] Ancla contra la Fase 3a (vector del piso, depto a depto): "
          f"{CSV_CORR_C.relative_to(REPO_ROOT)} vs {CSV_CORR_B.relative_to(REPO_ROOT)}")
    for p in (CSV_CORR_B, CSV_CORR_C):
        if not p.exists():
            raise ValueError(f"No existe {p}; ejecute primero la Fase 3a: "
                             "python scripts\\analisis_gs_sipsa_2027.py")
    cb = pd.read_csv(CSV_CORR_B, encoding="utf-8-sig")
    cc = pd.read_csv(CSV_CORR_C, encoding="utf-8-sig")
    kb = {canon(d): d for d in cb["Departamento"]}
    kc = {canon(d): d for d in cc["Departamento"]}
    check(len(kb) == 28 and len(kc) == 28, "Ambos CSVs del vector: 28 filas (27 + SAN ANDRES)",
          f"B={len(kb)}, C={len(kc)}")
    check(set(kb) == set(kc), "Mismas claves canonicas en ambos CSVs",
          f"solo_B={sorted(set(kb) - set(kc))}, solo_C={sorted(set(kc) - set(kb))}")
    for col in ("GS_orig_variante_B",):
        dif = max(abs(float(cb.loc[cb["Departamento"] == kb[k], col].iloc[0])
                      - float(cc.loc[cc["Departamento"] == kc[k], col].iloc[0]))
                  for k in kb)
        check(dif <= TOL_1, f"Paridad de vector: {col} identico en ambos CSVs",
              f"max|dif|={dif:.6f}")

    orig_b = {k: float(cb.loc[cb["Departamento"] == kb[k], "GS_orig_variante_B"].iloc[0]) for k in kb}
    orig_c = {k: float(cc.loc[cc["Departamento"] == kc[k], "GS_orig_variante_C"].iloc[0]) for k in kc}
    rec_b = {k: float(cb.loc[cb["Departamento"] == kb[k], "Recaudo_corregido_B"].iloc[0]) for k in kb}
    rec_c = {k: float(cc.loc[cc["Departamento"] == kc[k], "Recaudo_corregido_C"].iloc[0]) for k in kc}
    # Diferencia neta por departamento en el piso legal (suma cero sobre el origen)
    dist_piso = {k: orig_c[k] - orig_b[k] for k in kb}
    check(abs(sum(dist_piso.values())) <= TOL_1,
          "Redistribucion del piso: cero-suma (Sum GS_orig_variante_C == Sum GS_orig_variante_B)",
          f"suma de deltas={money(sum(dist_piso.values()))}")
    # Asignación positiva recibida por cada departamento de destino
    dist_pos = {k: dist_piso[k] + (BOG_TOTAL if k == "CUNDINAMARCA" else 0.0) for k in kb}
    check(abs(sum(dist_pos.values()) - BOG_TOTAL) <= TOL_1,
          "Suma de la distribucion positiva del piso == Bogota-origen",
          f"{money(sum(dist_pos.values()))} vs {money(BOG_TOTAL)}")
    dif_rec = max(abs((rec_c[k] - rec_b[k]) - dist_piso[k]) for k in kb)
    check(dif_rec <= TOL_1,
          "Consistencia interna del vector C: delta de recaudo == delta de origen por fila",
          f"max|dif|={dif_rec:.6f}")

    # Validación estricta: fórmula cruda reproduce la distribución del piso en los 27 departamentos del modelo
    sh_f, sh_h, sh_a = sh["slices"][SLICE_F], sh["slices"][SLICE_H], sh["slices"][SLICE_AGGR]
    check(set(sh["dest_keys"]) <= set(kb),
          "Todo destino de shares existe en el vector del piso (universo 27 + SAN ANDRES)")
    print("    [ANCLA: distribucion cruda (share crudo x slice) == distribucion del piso, por destino]")
    max_dif = 0.0
    for d in sh["dest_keys"]:
        raw = sh_f.get(d, 0.0) * BOG_F + sh_h.get(d, 0.0) * BOG_H + sh_a.get(d, 0.0) * BOG_OTROS
        dif = abs(raw - dist_pos.get(d, 0.0))
        max_dif = max(max_dif, dif)
    check(max_dif <= TOL_1,
          "Ancla Fase 3a: la formula cruda reproduce la distribucion del piso en los 27 destinos",
          f"max|dif|={max_dif:.6f} (tol +-${TOL_1:,.0f})")
    check(abs(dist_piso.get("SAN ANDRES", 0.0)) <= TOL_1,
          "SAN ANDRES (fuera del universo de shares): sin redistribucion en el piso",
          money(dist_piso.get("SAN ANDRES", 0.0)))
    print(f"    CUNDINAMARCA (piso): neto={money(dist_piso.get('CUNDINAMARCA', 0.0))} = "
          f"-{money(BOG_TOTAL)} retirado + {money(dist_pos.get('CUNDINAMARCA', 0.0))} share devuelto")

    # Diferencias de cobertura entre piso legal y archivo ML
    print("    [DIFERENCIAS DE UNIVERSO piso vs ML (legitimas, reportadas)]")
    for d in ren["missing"]:
        print(f"      {d:10s} recibe en el PISO {money(dist_pos.get(d, 0.0))} "
              "pero NO tiene fila ML -> su share se renormalizo entre los 25 destinos con fila")
    for d in ren["extra"]:
        nota = {"BOGOTA": "fila que CEDE el Bogota-origen en el ML (en el piso lo cede CUNDINAMARCA consolidada)",
                "URABA": "fila propia del ML consolidada luego en ANTIOQUIA; sin share SIPSA, intacta",
                "SAN ANDRES": "fuera del universo del modelo (EXCLUDED_ISLAS); sin share SIPSA, intacta"}[d]
        print(f"      {d:10s} {nota}")

    # Renormalización: distribución ML vs distribución del piso por receptor
    print("    [DISTRIBUCION por receptor: piso (share crudo) vs ML (renormalizado)]")
    delta = deltas["delta"]
    for d in sorted(paridad["receptores"], key=lambda k: -delta[k]):
        ml_d, piso_d = delta[d], dist_pos.get(d, 0.0)
        print(f"      {d:20s} piso={money(piso_d):>18s}  ML={money(ml_d):>18s}  "
              f"ajuste=+{money(ml_d - piso_d):>14s} (renormalizacion CHOCO/GUAVIARE)")
    neto_cun_piso = dist_piso.get("CUNDINAMARCA", 0.0)
    neto_cun_ml = delta.get("CUNDINAMARCA", 0.0) + delta.get("BOGOTA", 0.0)
    print(f"    [NETO CUNDINAMARCA consolidada] piso: -{money(BOG_TOTAL)} + share devuelto "
          f"{money(dist_pos.get('CUNDINAMARCA', 0.0))} = {money(neto_cun_piso)}")
    print(f"      ML (a nivel de archivo, antes de consolidar en build_ml_dataset): "
          f"BOGOTA {money(delta.get('BOGOTA', 0.0))} + CUNDINAMARCA {money(delta.get('CUNDINAMARCA', 0.0))} "
          f"= {money(neto_cun_ml)} (difiere del piso SOLO por la renormalizacion)")
    return {"dist_piso": dist_piso, "dist_pos": dist_pos}


# ── [7] Escritura del archivo NUEVO ─────────────────────────────────────────

def escribir_dst(ml, deltas, paridad):
    r"""Genera el nuevo archivo Excel aplicando los ajustes únicamente en las filas requeridas.

    Abre el archivo base en memoria mediante openpyxl, localiza las celdas de
    la columna de recaudo para las filas modificadas, actualiza sus valores y
    guarda el libro en una ruta de destino nueva. El archivo original no sufre
    ninguna alteración.

    Args:
        ml (dict): Datos y metadatos del archivo base ML.
        deltas (dict): Ajustes calculados por fila.
        paridad (dict): Clasificación de filas según si fueron modificadas o no.

    Raises:
        ValueError: Si la estructura interna del archivo no coincide con lo esperado.
    """
    print(f"\n[7] Escritura del archivo NUEVO {DST.relative_to(REPO_ROOT)}:")
    if DST.exists():
        print("    el archivo ya existia -> se REEMPLAZA (re-ejecucion segura, idempotente)")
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
    check(abs(float(fila_total[1].value) - ml["total_fila"]) <= TOL_1,
          "Fila TOTAL de la hoja == primera lectura (drift guard openpyxl vs pandas)",
          money(float(fila_total[1].value)))

    # Modificación precisa de celdas en columna 2 para las filas afectadas
    for k in paridad["cambiadas"]:
        parcheadas[k].value = float(ml["antes"][k] + deltas["delta"][k])
    wb.save(DST)
    wb.close()
    print(f"    {len(paridad['cambiadas'])} celdas parcheadas (solo columna 2, "
          "solo filas que cambian); etiquetas y fila TOTAL intactas")
    print(f"    guardado COMO NUEVO ARCHIVO: {DST}")
    print(f"    el SRC {SRC.name} NO fue modificado (solo se leyo; se verifica por hash)")


# ── [8] Verificacion post-escritura ─────────────────────────────────────────

def verificar_postescritura(ml, deltas, paridad, hash_antes):
    r"""Verifica en disco el archivo escrito y confirma que el archivo base no cambió.

    Comprueba que el archivo destino conserve etiquetas y fila de TOTAL, valida
    que los valores por fila coincidan con lo proyectado (tolerancia de centavos),
    confirma que las filas intactas sean idénticas al original y verifica el hash
    SHA-256 del archivo base. Además, simula la lectura con las funciones reales
    del pipeline (_load_domicilio_projection) para asegurar compatibilidad.

    Args:
        ml (dict): Datos del archivo base antes de la escritura.
        deltas (dict): Ajustes calculados por fila.
        paridad (dict): Clasificación de filas modificadas e intactas.
        hash_antes (str): Hash SHA-256 original del archivo base.

    Raises:
        ValueError: Si algún valor no coincide dentro de las tolerancias o el
            archivo base fue modificado.
    """
    print("\n[8] VERIFICACION POST-ESCRITURA (re-lectura desde disco):")
    raw = pd.read_excel(DST, header=0)
    check(list(raw.columns) == ["DEPARTAMENTO/SUBREGIÓN DOMICILIO RECAUDADOR",
                                "TOTAL RECAUDO PROYECTADO VIGENCIA 2027"],
          "El archivo nuevo mantiene los encabezados exactos", str(list(raw.columns)))
    depto_col, val_col = raw.columns[0], raw.columns[1]
    es_total = raw[depto_col].astype(str).str.upper().str.contains("TOTAL", na=False)
    deptos = raw[~es_total]
    check(deptos[depto_col].tolist() == ml["labels"],
          "Mismas 28 etiquetas, mismo orden, mismos acentos que el SRC")
    total_dst = float(raw.loc[es_total, val_col].iloc[0])
    check(abs(total_dst - ml["total_fila"]) <= TOL_CENT,
          "Fila TOTAL conservada tal cual (cero-suma; no fue tocada)",
          money(total_dst))

    despues = {key_ml(l): float(v) for l, v in zip(deptos[depto_col], deptos[val_col])}
    esperado = {k: ml["antes"][k] + v for k, v in deltas["delta"].items()}
    for k in ml["keys"]:
        check(abs(despues[k] - esperado[k]) <= TOL_CENT,
              f"Valor corregido en {k} == esperado",
              f"{money(despues[k])} vs {money(esperado[k])}")
    check(all(v > 0 for v in despues.values()), "Todos los valores del archivo nuevo son > 0")
    check(abs(sum(despues.values()) - ml["suma_filas"]) <= TOL_1,
          "Suma de las filas depto conservada vs SRC",
          f"{money(sum(despues.values()))} vs {money(ml['suma_filas'])}")
    gap_dst = total_dst - sum(despues.values())
    check(abs(gap_dst - ml["gap"]) <= TOL_1,
          "Brecha preexistente fila TOTAL vs suma conservada como en SRC "
          "(a nivel de centavo: ver residuo flotante en NOTAS)",
          f"gap={money(gap_dst)} vs {money(ml['gap'])}")

    # Verificación de que las filas no modificadas permanezcan idénticas al original
    max_intacta = max(abs(despues[k] - ml["antes"][k]) for k in paridad["intactas"])
    check(max_intacta <= TOL_PARIDAD,
          f"Paridad por fila: las {len(paridad['intactas'])} filas no tocadas "
          "identicas al SRC", f"max|dif|={max_intacta:.10f}")
    print(f"    [FILAS QUE CAMBIARON vs SRC: {len(paridad['cambiadas'])}] (fila, delta)")
    for k in paridad["cambiadas"]:
        print(f"      {k:20s} delta={deltas['delta'][k]:>+18,.2f}")

    # Verificación de integridad del archivo base (hash SHA-256 idéntico)
    check(sha256(SRC) == hash_antes,
          "SRC INTACTO: hash SHA-256 antes/despues identico", sha256(SRC)[:24] + "...")
    raw_o = pd.read_excel(SRC, header=0)
    es_total_o = raw_o[raw_o.columns[0]].astype(str).str.upper().str.contains("TOTAL", na=False)
    deptos_o = raw_o[~es_total_o]
    check(deptos_o[raw_o.columns[0]].tolist() == ml["labels"], "El SRC conserva sus etiquetas")
    check(abs(float(deptos_o[raw_o.columns[1]].sum()) - ml["suma_filas"]) <= TOL_1,
          "El SRC sigue intacto (suma de filas igual a la primera lectura)",
          money(float(deptos_o[raw_o.columns[1]].sum())))

    # Simulación de lectura mediante la función de carga del pipeline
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
    check(len(d) == N_ML_FILAS, "El lector carga las 28 filas depto (fila TOTAL descartada)",
          f"n={len(d)}")
    check(len(cargado) == N_ML_FILAS,
          "El lector produce 28 claves (BOGOTA y URABA quedan como claves propias)",
          f"n={len(cargado)}")
    check(abs(float(cargado.sum()) - ml["suma_filas"]) <= TOL_1,
          "El lector cierra la suma del universo", money(float(cargado.sum())))
    print("    [lectura del pipeline sobre el archivo nuevo]")
    for k in ("ANTIOQUIA", "URABA", "BOGOTA", "CUNDINAMARCA", "ATLANTICO"):
        print(f"      {k:12s} Recaudo_Domicilio_2027 = {money(float(cargado.get(k, 0.0)))}")
    print("      (en build_ml_dataset, src/wrangling.py, URABA se consolida en ANTIOQUIA y")
    print("       BOGOTA en CUNDINAMARCA ANTES de calcular sF = max(0, Origen - Domicilio))")
    ant = float(cargado.get("ANTIOQUIA", 0.0)) + float(cargado.get("URABA", 0.0))
    cun = float(cargado.get("CUNDINAMARCA", 0.0)) + float(cargado.get("BOGOTA", 0.0))
    print(f"      ANTIOQUIA consolidada (ANT + URABA)   = {money(ant)}")
    print(f"      CUNDINAMARCA consolidada (CUN + BOG)  = {money(cun)}  "
          "(ya SIN el Bogota-origen: cedido y redistribuido por SIPSA)")


# ── [9] Resumen, notas y rollback ────────────────────────────────────────────

def imprimir_resumen(deltas):
    r"""Imprime en consola la tabla comparativa con los valores de recaudo antes y después del ajuste.

    Args:
        deltas (dict): Diccionario que contiene las filas detalladas del ajuste.
    """
    print("\n" + "=" * 112)
    print("RESUMEN ANTES/DESPUES (fila, antes, delta, despues):")
    print(f"  {'FILA':24s} {'ANTES':>18s} {'DELTA':>18s} {'DESPUES':>18s}")
    for label, antes, d, despues in deltas["rows"]:
        marca = "" if abs(d) <= 0.005 else "  <-- corregida"
        print(f"  {label:24s} {money(antes):>18s} {d:>+18,.2f} {money(despues):>18s}{marca}")
    suma_d = sum(r[2] for r in deltas["rows"])
    print(f"  {'SUMA DELTAS':24s} {'':>18s} {suma_d:>+18,.2f}")
    print("=" * 112)


def imprimir_notas():
    r"""Imprime en consola aclaraciones sobre la estructura de datos y tolerancias de redondeo."""
    print("\nNOTAS DE CALIDAD DE DATOS (condiciones preexistentes, NO corregidas):")
    print("  - La fila TOTAL del archivo ($65.666.527.207,99) no coincide con la suma de")
    print("    las 28 filas depto ($65.822.311.679,52; brecha -$155.784.471,53). Es una")
    print("    condicion del archivo original heredada del GS_B (documentada por la Fase")
    print("    2b); este script la respeta (identidad estructural) y el loader del")
    print("    pipeline descarta la fila TOTAL.")
    print("  - CHOCO y GUAVIARE son destinos de shares SIPSA pero NO tienen fila en el")
    print("    universo ML (verificado contra el archivo real): sus shares se excluyeron y")
    print("    los slices se renormalizaron entre los 25 destinos con fila (ver [3]).")
    print("  - El residuo CHOCO de la Fase 2b ($30.246,37) queda en la fila BOGOTA D.C.:")
    print("    es un artefacto de redondeo del universo de la 2b, no parte del slice")
    print("    SIPSA que esta fase redistribuye.")
    print("  - Los shares del CSV suman 1 con ruido de flotante de la fuente (1e-16); la")
    print("    renormalizacion divide por la suma REAL de los presentes, no por 1-excl.")
    print("  - Residuo flotante de la correccion cero-suma: ~1 centavo (dentro de la")
    print("    tolerancia +-$1). Las anclas de la Fase 3a (BogF ,96 / BogH ,09 /")
    print("    BogOtros ,01 / total ,07) vienen redondeadas a 2 decimales: los tres")
    print("    slices muestran suma ,06 mientras el total ancla ,07 es el redondeo del")
    print("    flotante real (~,065). La Fase 3a reconcilio estas dos derivaciones")
    print("    (segmentacion 2b vs detalle 3a) a +-$1, la misma tolerancia de aqui.")


def imprimir_siguiente_paso():
    r"""Imprime en consola las instrucciones para actualizar la configuración del pipeline."""
    print("\nSIGUIENTE PASO (SEPARADO — este script NO lo hace): repoint + regeneracion")
    print("  1. Repoint del loader (src/config.py, constante PROYECCION_DOMICILIO_PATH):")
    print("     Valor act. : DATA_DIR / 'Proyeccion_recaudo_domicilio_GS_B_2027.xlsx'")
    print(f"     Valor prop.: DATA_DIR / '{DST.name}'")
    print("  2. Regenerar el dataset ML (el archivo solo entra via proyecciones):")
    print("       python scripts\\regenerate_ml_dataset.py")
    print("       python scripts\\generar_datasets_escenarios.py")
    print("  3. Re-correr el pipeline completo:")
    print("       python scripts\\run_pipeline.py --escenario C7")
    print("  Mientras no se repunte, el pipeline sigue leyendo el archivo GS_B y el")
    print("  modelo ML no cambia en nada (el archivo nuevo es solo una copia adicional).")
    print("  Rollback del repoint: devolver la constante al valor actual (GS_B) y")
    print("  re-ejecutar los pasos 2-3.")


def imprimir_rollback():
    r"""Imprime en consola el procedimiento de reversión de cambios en caso de contingencia."""
    print("\nROLLBACK (3 niveles, del mas leve al mas grave):")
    print(f"  1. Solo el archivo nuevo: ELIMINAR {DST.name} de data\\.")
    print(f"     (El SRC {SRC.name} nunca fue modificado por este script.)")
    print(f"  2. Loader: si el paso posterior ya repunto PROYECCION_DOMICILIO_PATH")
    print(f"     (src/config.py) a '{DST.name}', devolverla a '{SRC.name}' y regenerar")
    print("     el dataset ML + pipeline (ver SIGUIENTE PASO).")
    print("  3. Base completa ML: el archivo GS_B es el rollback de la variante B;")
    print("     el original 'Proyeccion_recaudo_domicilio_2027.xlsx' es la base pura.")


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    r"""Ejecuta el flujo completo de la Fase 3c para generar la proyección corregida.

    Coordina la carga del archivo base, lectura y renormalización de porcentajes
    SIPSA, cálculo y validación de deltas, escritura del archivo destino y
    verificación posterior de integridad.
    """
    print("=" * 112)
    print("FASE 3c — APLICAR CORRECCION GS (VARIANTE C) AL UNIVERSO DOMICILIO DEL ML")
    print(f"Archivo NUEVO: '{DST.name}' (transformacion de '{SRC.name}')")
    print("(Bogota-origen cedido por la fila BOGOTA D.C. y redistribuido por shares SIPSA")
    print(" del mercado de Bogota, Fase 3a; renormalizado por CHOCO/GUAVIARE sin fila ML;")
    print(" el SRC no se toca; el loader NO se repunta en este paso)")
    print("=" * 112)
    print(f"Bogota-origen 2027 redistribuido: {money(BOG_TOTAL)} "
          f"(BogF {money(BOG_F)} / BogH {money(BOG_H)} / BogOtros {money(BOG_OTROS)})")

    ml = cargar_src()
    hash_antes = sha256(SRC)
    sh = cargar_shares()
    ren = construir_renormalizacion(ml, sh)
    deltas = construir_deltas(ml, sh, ren)
    paridad = validar_deltas(ml, ren, deltas)
    anclar_fase_3a(ml, sh, ren, deltas, paridad)
    imprimir_resumen(deltas)

    escribir_dst(ml, deltas, paridad)               # solo si TODO lo anterior paso
    verificar_postescritura(ml, deltas, paridad, hash_antes)
    imprimir_notas()
    imprimir_siguiente_paso()
    imprimir_rollback()

    print("\n" + "=" * 112)
    print(f"[OK] Archivo corregido escrito en: {DST}")
    print(f"[OK] El SRC {SRC.name} quedo intacto (hash SHA-256 verificado).")
    print("[OK] Pendiente (paso separado): repoint de PROYECCION_DOMICILIO_PATH + "
          "regeneracion del dataset ML + pipeline C7.")
    print("=" * 112)


if __name__ == "__main__":
    try:
        main()
    except PermissionError as e:
        print(f"\nERROR: no se pudo escribir {DST.name} "
              f"(¿abierto o bloqueado en Excel?): {e}")
        print("Cierre el archivo en Excel y vuelva a ejecutar: "
              "python scripts\\aplicar_correccion_gs_ml_c.py")
        print("No quedo ningun estado parcial: el SRC no fue modificado en este intento.")
        sys.exit(1)
