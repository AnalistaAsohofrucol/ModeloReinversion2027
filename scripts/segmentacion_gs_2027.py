# -*- coding: utf-8 -*-
r"""Segmentación del recaudo en Grandes Superficies (2027) por línea y departamento.

Este script implementa la Fase 1b del análisis de Grandes Superficies (GS).
Desglosa el recaudo proyectado para 2027 según su origen territorial para los 8
grandes recaudadores comerciales (Éxito, Olímpica, Jerónimo Martins, D1, Cencosud,
Corbeta, PriceSmart y Makro), clasificando cada producto en Frutas, Hortalizas u
Otros, y agregando las cifras por departamento.

Constituye la base de datos de entrada para la corrección de domicilio a origen
(Fase 2, Variante B en `scripts/analisis_gs_2027.py`). La formulación matemática
completa de las variantes de recaudo se encuentra documentada en
`docs/scripts/metodologia_variantes_a_b_gs.md`.

Insumos principales (`data/Proyección CFH 2027.xlsx`):
  - 'PROYECCIÓN ORIGEN GS 2027': detalle por producto a nivel de recaudador,
    departamento y municipio.
  - 'Total_GS_2027_Origen': tabla pivote oficial con el total por recaudador
    (ancla de conciliación).
  - 'Categorias_Frutas_Hortalizas': catálogo de clasificación de productos en
    Frutas, Hortalizas o grupo No Identificado (Otros).

Salidas (`data/results/analisis_gs/`):
  - `gs_segmentacion_2027.csv`: detalle por superficie y departamento.
  - `gs_segmentacion_totales_2027.csv`: totales por recaudador y verificación contra pivote.
  - `gs_segmentacion_2027.xlsx`: libro espejo con hojas de detalle y totales.

Uso:
    python scripts/segmentacion_gs_2027.py
"""

import sys
import unicodedata
from pathlib import Path

import pandas as pd

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT))

from src.wrangling import clean_depto_name  # noqa: E402

# ── Constantes y tolerancias de control (en COP) ─────────────────────────────
GS_ORIG_2027_TOTAL = 6_472_459_651  # Total nacional de recaudo origen GS 2027 (Fase 1a)
TOL_1 = 1.0       # Tolerancia de máximo $1 peso por redondeo en validaciones monetarias
MATCH_EPS = 0.01  # Margen de 1 centavo para diferencias de redondeo entre subtotales e hijos

DATA_DIR = REPO_ROOT / "data"
OUT_DIR = DATA_DIR / "results" / "analisis_gs"
MAPEO_FASE1A = OUT_DIR / "gs_mapeo_productos.csv"

# 8 recaudadores de Grandes Superficies (claves cortas)
RECAUDADORES = ["EXITO", "OLIMPICA", "JMARTINS", "D1", "CENCOSUD", "CORBETA", "PRICESMART", "MAKRO"]
FULL_REC_NAMES = {
    "ALMACENES EXITO S.A.", "CENCOSUD COLOMBIA S.A.",
    "COLOMBIANA DE COMERCIO SA SIGLAS CORBETA SA Y/O ALKOSTO SA", "D1 S A S",
    "JERONIMO MARTINS COLOMBIA S.A.S.", "MAKRO SUPERMAYORISTA S A S",
    "PRICESMART COLOMBIA S.A.S.", "SUPERTIENDAS Y DROGUERIAS OLIMPICA S.A.",
}

# Filas de nivel departamento reconocidas en la hoja de detalle:
# 32 departamentos + BOGOTA D.C. + SAN ANDRES + URABA (sub-región) +
# GUAJIRA (forma corta de LA GUAJIRA usada por la hoja).
DEPTO_LEVEL = {
    "AMAZONAS", "ANTIOQUIA", "ARAUCA", "ATLANTICO", "BOGOTA", "BOLIVAR", "BOYACA",
    "CALDAS", "CAQUETA", "CASANARE", "CAUCA", "CESAR", "CHOCO", "CORDOBA",
    "CUNDINAMARCA", "GUAINIA", "GUAVIARE", "HUILA", "LA GUAJIRA", "MAGDALENA",
    "META", "NARINO", "NORTE DE SANTANDER", "PUTUMAYO", "QUINDIO", "RISARALDA",
    "SAN ANDRES", "SANTANDER", "SUCRE", "TOLIMA", "VALLE DEL CAUCA", "VAUPES",
    "VICHADA",
    "URABA",    # sub-región de Antioquia: fila propia en la hoja
    "GUAJIRA",  # forma corta de La Guajira en la hoja
}

# Estandarización de nombres para salidas (sin consolidar):
# BOGOTA y URABA se mantienen como filas propias (su consolidación en Cundinamarca
# y Antioquia se ejecuta en la etapa 0 del modelo).
DEPTO_DISPLAY = {"GUAJIRA": "LA GUAJIRA"}

# Palabras clave de referencia para diagnóstico de posibles trampas por subcadenas.
# No se utilizan para clasificar; la asignación real se hace por coincidencia exacta.
FRUTAS_KW = ["AGUACATE HASS", "PLATANO", "AGUACATE", "LIMON", "MANGO", "ARANDANO",
             "GULUPA", "NARANJA", "TOMATE DE ARBOL", "PIÑA", "PIA", "FRESA", "MARACUYA",
             "PAPAYA", "UCHUVA", "LIMA TAHITI"]
HORT_KW = ["TOMATE", "LECHUGA", "CEBOLLA DE BULBO", "ZANAHORIA",
           "CHAMPINONES", "CHAMPIONES", "HONGOS", "CEBOLLA DE RAMA", "PIMENTON"]

# Clasificación de respaldo para productos no cubiertos por la hoja 'Categorias_Frutas_Hortalizas'.
# Clave: nombre normalizado del producto.
MANUAL = {
    "COCO": ("FRUTAS", "manual: coco, fruta (SIPSA)"),
    "BANANO": ("FRUTAS", "manual: banano/platano; el modelo consolida PLATANO en frutas"),
    "CIDRA": ("FRUTAS", "manual: cidra, citrico"),
    "MADRONO": ("FRUTAS", "manual: madrono, fruta"),
    "FRUTA MIXTA": ("FRUTAS", "manual: generico de frutas"),
    "KUMQUAT": ("FRUTAS", "manual: kumquat, citrico"),
    "MELOCOTON": ("FRUTAS", "manual: melocoton = durazno"),
    "CHONTADURO": ("FRUTAS", "manual: chontaduro, fruta de palma"),
    "CIDRON": ("FRUTAS", "manual: cidron, citrico"),
    "CORONILLA": ("FRUTAS", "manual: coronilla = guayaba coronilla"),
    "COROZO": ("FRUTAS", "manual: corozo, fruta de palma"),
    "RAIZ CHINA1": ("HORTALIZAS", "manual: variante tipografica de RAIZ CHINA (hoja Categorias: HORTALIZA)"),
    "GUASCA": ("HORTALIZAS", "manual: hierba culinaria; criterio hoja Categorias (cilantro/perejil)"),
    "OREGANO": ("HORTALIZAS", "manual: hierba culinaria; criterio hoja Categorias"),
    "HIERBABUENA": ("HORTALIZAS", "manual: hierba culinaria; criterio hoja Categorias"),
    "ALBAHACA": ("HORTALIZAS", "manual: hierba culinaria; criterio hoja Categorias"),
    "TOMILLO": ("HORTALIZAS", "manual: hierba culinaria; criterio hoja Categorias"),
    "ROMERO": ("HORTALIZAS", "manual: hierba culinaria; criterio hoja Categorias"),
    "LAUREL": ("HORTALIZAS", "manual: hierba culinaria; criterio hoja Categorias"),
    "HINOJO": ("HORTALIZAS", "manual: hinojo, hortaliza de bulbo / hierba culinaria"),
    "VERDURA MIXTA": ("HORTALIZAS", "manual: generico de hortalizas"),
    "GUISANTES": ("HORTALIZAS", "manual: guisante/arveja fresca, hortaliza"),
    "ARVEJA": ("HORTALIZAS", "manual: arveja fresca, hortaliza (SIPSA)"),
    "HABAS": ("HORTALIZAS", "manual: haba fresca, hortaliza"),
    "GERMINADOS": ("HORTALIZAS", "manual: brotes comestibles"),
    "PAPA": ("NO_IDENTIFICADO", "manual: tuberculo, fuera de los grupos de frutas y hortalizas"),
    "NAME": ("NO_IDENTIFICADO", "manual: name, tuberculo andino"),
    "YUCA": ("NO_IDENTIFICADO", "manual: yuca, tuberculo/raiz"),
    "AROMATICA": ("NO_IDENTIFICADO", "manual: mezcla de hierbas de infusion (no culinarias)"),
    "JENGIBRE": ("NO_IDENTIFICADO", "manual: rizoma-especia"),
    "PULPAS": ("NO_IDENTIFICADO", "manual: pulpa procesada; no aparece en la proyeccion 2027"),
    "MAIZ": ("NO_IDENTIFICADO", "manual: cereal"),
    "ARRACACHA": ("NO_IDENTIFICADO", "manual: tuberculo/raiz andina"),
    "CUBIO": ("NO_IDENTIFICADO", "manual: tuberculo andino"),
    "FRIJOL": ("NO_IDENTIFICADO", "manual: legumbre, ambiguedad fresco/seco"),
    "BATATA": ("NO_IDENTIFICADO", "manual: tuberculo"),
    "CHUGUA": ("NO_IDENTIFICADO", "manual: tuberculo andino (papa chugua)"),
    "MAZORCA": ("NO_IDENTIFICADO", "manual: cereal (choclo)"),
    "BALU": ("NO_IDENTIFICADO", "manual: legumbre/forraje"),
    "ALFALFA": ("NO_IDENTIFICADO", "manual: forraje"),
    "FLORES": ("NO_IDENTIFICADO", "manual: flores, no clasificable"),
    "VITORIA": ("NO_IDENTIFICADO", "manual: sin referencia SIPSA"),
    "BOLO": ("NO_IDENTIFICADO", "manual: sin referencia SIPSA"),
    "HOJAS": ("NO_IDENTIFICADO", "manual: generico sin especificar"),
    "CIMARRON": ("NO_IDENTIFICADO", "manual: ambiguo (cilantro cimarron ya clasificado aparte)"),
    "ULLUCO": ("NO_IDENTIFICADO", "manual: tuberculo andino"),
    "PIPILANGA": ("NO_IDENTIFICADO", "manual: sin referencia clara (posible pepino pipilanga)"),
    "CURCUMA": ("NO_IDENTIFICADO", "manual: especia (rizoma)"),
    "NUEZ": ("NO_IDENTIFICADO", "manual: fruto seco"),
    "SABILA": ("NO_IDENTIFICADO", "manual: planta medicinal"),
    "PALMITO": ("NO_IDENTIFICADO", "manual: procesado (corazon de palma)"),
    "SOPA": ("NO_IDENTIFICADO", "manual: sin referencia (posible preparado)"),
    "TALLOS": ("NO_IDENTIFICADO", "manual: generico sin especificar"),
    "YACON": ("NO_IDENTIFICADO", "manual: raiz andina"),
    "MALANGA": ("NO_IDENTIFICADO", "manual: tuberculo"),
    "LENTEJA": ("NO_IDENTIFICADO", "manual: legumbre; valor neto negativo en el detalle"),
}

# Notas de advertencia sobre productos propensos a falsas coincidencias por subcadenas
NOTAS_ESPECIALES = {
    "ESPINACA": "hoja Categorias: HORTALIZA. Trampa substring del modelo: "
                "contiene PINA -> palabra clave FRUTAS; corregido a HORTALIZAS",
    "MANGOSTINO": "hoja Categorias: FRUTA. Palabra clave MANGO aplica por substring; "
                  "clasificacion correcta por coincidencia",
    "TOMATE TAMARILLO": "hoja Categorias: FRUTA. Trampa substring del modelo: "
                        "TOMATE (sin ARBOL) -> HORTALIZAS; el tamarillo es fruta",
    "PAPAYAS": "hoja Categorias: FRUTA. Palabra clave PAPAYA aplica por substring",
    "CHAMPINONES Y OTROS HONGOS": "hoja Categorias: HORTALIZA. Palabra clave HONGOS aplica",
    "PRODUCTO NO IDENTIFICADO": "permanece NO_IDENTIFICADO (bucket de la fuente)",
    "OTROS NO SUJETOS": "bucket de no sujetos (hoja Categorias: OTRO); permanece NO_IDENTIFICADO",
}
NOTA_CATEGORIAS = "hoja Categorias_Frutas_Hortalizas del archivo fuente"


# ── Funciones auxiliares ─────────────────────────────────────────────────────

def strip_accents(text):
    """Elimina tildes y marcas diacríticas de una cadena de texto.

    Args:
        text (str): Texto de entrada a procesar.

    Returns:
        str: Cadena de texto resultante sin tildes ni acentos.
    """
    s = unicodedata.normalize("NFD", str(text))
    return "".join(c for c in s if not unicodedata.combining(c))


def norm(text):
    """Normaliza un texto a mayúsculas, sin tildes y sin espacios adicionales.

    Args:
        text (str): Cadena de texto a estandarizar.

    Returns:
        str: Texto normalizado en mayúsculas y sin acentos.
    """
    return strip_accents(text).upper().strip()


def rec_key(name):
    """Identifica la clave corta de un recaudador de grandes superficies.

    Args:
        name (str): Razón social o nombre del recaudador en la hoja de cálculo.

    Returns:
        str | None: Clave corta del recaudador (ej. 'EXITO', 'D1') o None si no coincide.
    """
    n = " ".join(norm(name).split())
    for k in ("EXITO", "OLIMPICA", "JERONIMO", "CENCOSUD", "CORBETA", "PRICESMART", "MAKRO", "D1"):
        if k in n:
            return {"JERONIMO": "JMARTINS"}.get(k, k)
    return None


def money(x):
    """Formatea una cantidad monetaria con separadores de miles y dos decimales.

    Args:
        x (float | int): Valor monetario en pesos colombianos (COP).

    Returns:
        str: Texto formateado con dos cifras decimales.
    """
    return f"{x:,.2f}"


def money0(x):
    """Formatea una cantidad monetaria con separadores de miles redondeada a enteros.

    Args:
        x (float | int): Valor monetario en pesos colombianos (COP).

    Returns:
        str: Texto formateado sin decimales.
    """
    return f"{x:,.0f}"


def check(cond, label, detail=""):
    """Valida una condición y lanza un error explicativo si la prueba falla.

    Args:
        cond (bool): Expresión booleana evaluada.
        label (str): Nombre o descripción breve de la verificación.
        detail (str, optional): Detalle cuantitativo complementario.

    Raises:
        ValueError: Si la condición es falsa.
    """
    status = "PASS" if cond else "FAIL"
    print(f"  [{status}] {label}" + (f"  ->  {detail}" if detail else ""))
    if not cond:
        raise ValueError(f"VALIDACION FALLIDA: {label}  ->  {detail}")


def find_xlsx(folder, target_ascii):
    """Localiza un archivo Excel en una carpeta comparando nombres normalizados.

    Args:
        folder (Path | str): Ruta del directorio de búsqueda.
        target_ascii (str): Nombre de archivo objetivo sin tildes.

    Returns:
        Path: Ruta al archivo Excel encontrado.

    Raises:
        FileNotFoundError: Si no se encuentra un archivo coincidente en la carpeta.
    """
    for p in Path(folder).glob("*.xlsx"):
        if norm(p.name) == norm(target_ascii):
            return p
    raise FileNotFoundError(f"No se encontro {target_ascii} en {folder}")


def sheet_by_norm(xl, pattern_ascii):
    """Busca el nombre exacto de una hoja en un libro Excel normalizando texto.

    Args:
        xl (pd.ExcelFile): Objeto de archivo Excel abierto.
        pattern_ascii (str): Nombre o patrón de la hoja buscada.

    Returns:
        str: Nombre real de la pestaña encontrada en el libro.

    Raises:
        ValueError: Si no se encuentra la hoja o si existen múltiples coincidencias.
    """
    hits = [s for s in xl.sheet_names if norm(s) == norm(pattern_ascii)]
    if len(hits) != 1:
        raise ValueError(f"Hoja {pattern_ascii!r}: {len(hits)} coincidencias en {xl.sheet_names}")
    return hits[0]


def clasificar(key, cat_map):
    """Clasifica un producto en FRUTAS, HORTALIZAS o NO_IDENTIFICADO por coincidencia exacta.

    Consulta en primer lugar el catálogo de la hoja 'Categorias_Frutas_Hortalizas'
    y como respaldo la tabla manual. Lanza error si el producto no tiene regla
    explícita asignada para evitar omisiones silenciosas.

    Args:
        key (str): Nombre normalizado del producto.
        cat_map (dict): Catálogo de productos y categorías de la hoja fuente.

    Returns:
        tuple[str, str]: Tupla con la categoría ('FRUTAS', 'HORTALIZAS' o
            'NO_IDENTIFICADO') y la nota descriptiva del origen de la regla.

    Raises:
        KeyError: Si el producto no existe en ninguna de las fuentes de clasificación.
    """
    if key in cat_map:
        linea = {"FRUTA": "FRUTAS", "HORTALIZA": "HORTALIZAS", "OTRO": "NO_IDENTIFICADO"}[cat_map[key]]
        return linea, NOTAS_ESPECIALES.get(key, NOTA_CATEGORIAS)
    if key in MANUAL:
        return MANUAL[key]
    raise KeyError(f"Producto sin clasificacion explicita: {key!r} "
                   f"(no esta en Categorias ni en la tabla MANUAL)")


def linea_keyword(nombre_key):
    """Identifica la línea productiva por subcadenas para diagnóstico de trampas.

    Esta rutina replica el criterio simple de palabras clave y sirve exclusivamente
    para diagnosticar discrepancias frente a la clasificación exacta.

    Args:
        nombre_key (str): Nombre normalizado del producto a analizar.

    Returns:
        str: 'FRUTAS', 'HORTALIZAS' o cadena vacía si no detecta coincidencias.
    """
    n = nombre_key
    if "TOMATE DE ARBOL" in n:
        return "FRUTAS"
    if "TOMATE" in n:
        return "HORTALIZAS"
    if any(norm(k) in n for k in FRUTAS_KW):
        return "FRUTAS"
    if any(norm(k) in n for k in HORT_KW):
        return "HORTALIZAS"
    return ""


def depto_level_name(name):
    """Valida si un texto corresponde al nombre de una fila de nivel departamento.

    Args:
        name (str): Texto o celda a validar.

    Returns:
        str | None: Nombre estandarizado del departamento si es válido, o None en caso contrario.
    """
    if not isinstance(name, str):
        return None
    t = strip_accents(clean_depto_name(name))
    return t if t in DEPTO_LEVEL else None


def depto_display(name):
    """Aplica el nombre canónico de presentación a un departamento.

    Args:
        name (str): Nombre de entrada del departamento.

    Returns:
        str: Nombre formateado para los archivos de salida (ej. 'LA GUAJIRA').
    """
    t = strip_accents(clean_depto_name(name))
    return DEPTO_DISPLAY.get(t, t)


# ── Carga de fuentes ─────────────────────────────────────────────────────────

def cargar():
    """Carga los insumos requeridos desde el archivo Excel de proyecciones 2027.

    Lee la hoja de detalle de recaudo origen por producto y municipio, la tabla
    pivote de control por recaudador y el catálogo de categorías de productos.

    Returns:
        dict: Insumos estructurados con DataFrames, mapeos y metadatos de columnas.

    Raises:
        ValueError: Si la estructura de hojas, recaudadores o totales del libro
            presenta anomalías respecto a lo esperado.
    """
    print("=" * 100)
    print("SEGMENTACION GS 2027 — RECAUDO ORIGEN POR SUPERFICIE x DEPARTAMENTO x FRUTAS/HORTALIZAS/OTROS")
    print("(paso previo a la Fase 2, variante B; NO modifica el pipeline de produccion)")
    print("=" * 100)

    cfh_path = find_xlsx(DATA_DIR, "Proyeccion CFH 2027.xlsx")
    print(f"[1] Fuente: {cfh_path.name}  (lectura read-only)")
    xl = pd.ExcelFile(cfh_path)
    print(f"    hojas: {xl.sheet_names}")

    # Categorias del archivo fuente para clasificacion exacta
    cat = pd.read_excel(cfh_path, sheet_name=sheet_by_norm(xl, "Categorias_Frutas_Hortalizas"), header=0)
    cat_map = {norm(r.iloc[0]): strip_accents(str(r.iloc[1])).upper().strip() for _, r in cat.iterrows()}

    # Tabla pivote oficial: total por recaudador para conciliacion
    print("[2] Pivote 'Total_GS_2027_Origen' (total por superficie, ancla de reconciliacion)...")
    piv_raw = pd.read_excel(cfh_path, sheet_name=sheet_by_norm(xl, "Total_GS_2027_Origen"), header=None)
    hdr_idx = None
    for i in range(len(piv_raw)):
        if norm(piv_raw.iloc[i, 0]) == "ETIQUETAS DE FILA":
            hdr_idx = i
            break
    if hdr_idx is None:
        raise ValueError("Pivote Total_GS_2027_Origen: no se encontro la fila de encabezados")
    piv_val_col = None
    for j in range(1, piv_raw.shape[1]):
        if norm(piv_raw.iloc[hdr_idx, j]).startswith("SUMA DE"):
            piv_val_col = j
            break
    if piv_val_col is None:
        raise ValueError("Pivote Total_GS_2027_Origen: no se encontro la columna 'Suma de ...'")
    piv = {}
    piv_total = None
    for i in range(hdr_idx + 1, len(piv_raw)):
        etiqueta = piv_raw.iloc[i, 0]
        if not isinstance(etiqueta, str):
            continue
        if norm(etiqueta) == "TOTAL GENERAL":
            piv_total = float(pd.to_numeric(piv_raw.iloc[i, piv_val_col], errors="coerce"))
            continue
        rk = rec_key(etiqueta)
        if rk is None:
            raise ValueError(f"Pivote Total_GS_2027_Origen: fila sin recaudador conocido: {etiqueta!r}")
        piv[rk] = float(pd.to_numeric(piv_raw.iloc[i, piv_val_col], errors="coerce"))
    if set(piv) != set(RECAUDADORES):
        raise ValueError(f"Pivote Total_GS_2027_Origen: se esperaban los 8 GS, hay {sorted(piv)}")
    if piv_total is None:
        raise ValueError("Pivote Total_GS_2027_Origen: no se encontro la fila 'Total general'")

    # Detalle de proyeccion origen por producto y municipio
    print("[3] Hoja de detalle 'PROYECCION ORIGEN GS 2027' (recaudador -> depto -> municipio)...")
    raw = pd.read_excel(cfh_path, sheet_name=sheet_by_norm(xl, "PROYECCION ORIGEN GS 2027"), header=None)
    body = raw.iloc[1:, :].reset_index(drop=True)

    header = [norm(c) for c in raw.iloc[0, :].tolist()]
    tg_cols = [j for j in range(1, raw.shape[1]) if header[j] == "TOTAL GENERAL"]
    if len(tg_cols) != 1:
        raise ValueError(f"Detalle 2027: se esperaba 1 columna 'TOTAL GENERAL', hay {len(tg_cols)}")
    tg_col = tg_cols[0]
    prod_pos = {}
    for j in range(1, raw.shape[1]):
        h = header[j]
        if h in ("NAN",) or "TOTAL" in h or h == "CONCEPTO":
            continue
        prod_pos.setdefault(h, []).append(j)
    unnamed = [j for j in range(1, raw.shape[1]) if header[j] == "NAN"]
    val_cols = [j for pos in prod_pos.values() for j in pos] + [tg_col]
    print(f"    {len(prod_pos)} productos, columna TOTAL GENERAL = {tg_col}, "
          f"columnas sin encabezado (excluidas): {unnamed}")

    # Verificacion opcional contra el mapeo de productos de la Fase 1a
    csv_map = None
    if MAPEO_FASE1A.exists():
        m = pd.read_csv(MAPEO_FASE1A, encoding="utf-8-sig")
        csv_map = {norm(r["producto"]): r["linea"] for _, r in m.iterrows()}
        print(f"[4] Cross-check contra {MAPEO_FASE1A.name} ({len(csv_map)} productos Fase 1a)...")
    else:
        print("[4] Cross-check Fase 1a: gs_mapeo_productos.csv no presente (se omite)...")

    return {"path": cfh_path, "xl": xl, "cat_map": cat_map, "piv": piv,
            "piv_total": piv_total, "raw": raw, "body": body,
            "prod_pos": prod_pos, "tg_col": tg_col, "val_cols": val_cols,
            "unnamed": unnamed, "csv_map": csv_map}


# ── Jerarquía territorial y consolidación ────────────────────────────────────

def parsear_jerarquia(D):
    """Identifica las filas de nivel departamento sumando los municipios hijos.

    Dado que los departamentos no siguen un orden alfabético estricto y que varios
    municipios comparten nombre con departamentos, el algoritmo avanza acumulando
    los vectores de municipios hijos hasta cerrar exactamente el subtotal reportado
    por la fila departamental.

    Args:
        D (dict): Insumos leídos desde Excel devueltos por `cargar()`.

    Returns:
        list[tuple]: Lista de tuplas con (recaudador, nombre_departamento,
            vector_valores, conteo_municipios).

    Raises:
        ValueError: Si los municipios hijos no cierran el subtotal del departamento
            o si la suma de departamentos no coincide con la fila del recaudador.
    """
    print("[5] Parseo de jerarquia recaudador -> depto -> municipio (cierre por suma)...")
    body = D["body"]
    val_cols = D["val_cols"]
    tg_col = D["tg_col"]

    def fila_vec(i):
        """Convierte una fila del DataFrame en un vector numérico limpio de valores."""
        return pd.to_numeric(body.iloc[i, val_cols], errors="coerce").fillna(0.0)

    c0 = body.iloc[:, 0].astype(str)
    rec_rows = [i for i in range(len(body)) if rec_key(c0.iloc[i]) is not None]
    matched = {" ".join(norm(v).split()) for v in c0.iloc[rec_rows]}
    desconocidos = matched - FULL_REC_NAMES
    if desconocidos:
        raise ValueError(f"Detalle 2027: posible colision de recaudador: {desconocidos}")
    if len(rec_rows) != len(RECAUDADORES) or {rec_key(c0.iloc[i]) for i in rec_rows} != set(RECAUDADORES):
        raise ValueError(f"Detalle 2027: se esperaban exactamente los 8 GS, "
                         f"hay {len(rec_rows)} filas recaudador")

    resultados = []   # (rec, depto_level_name, vec, n_municipios)
    for bi, r0 in enumerate(rec_rows):
        rec = rec_key(c0.iloc[r0])
        r1 = rec_rows[bi + 1] if bi + 1 < len(rec_rows) else len(body)
        rec_vec = fila_vec(r0)
        depto_sum = pd.Series(0.0, index=val_cols)
        i = r0 + 1
        n_deptos = 0
        while i < r1:
            dn = depto_level_name(body.iloc[i, 0])
            if dn is None:
                raise ValueError(
                    f"Bloque {rec}: fila {i + 1} no es nivel departamento ni municipio "
                    f"consumible: {body.iloc[i, 0]!r} (jerarquia rota)")
            vec = fila_vec(i)
            j = i + 1
            run = pd.Series(0.0, index=val_cols)
            cerrado = False
            while j < r1:
                run = run.add(fila_vec(j), fill_value=0.0)
                siguiente = depto_level_name(body.iloc[j + 1, 0]) if j + 1 < r1 else "FIN_BLOQUE"
                # Tolerancia de centavos para diferencias de redondeo en la hoja
                if float((run - vec).abs().max()) <= MATCH_EPS and siguiente is not None:
                    cerrado = True
                    break
                j += 1
            if not cerrado:
                acum = float(run[tg_col])
                esp = float(vec[tg_col])
                raise ValueError(
                    f"Bloque {rec}, depto {dn} (fila {i + 1}): los municipios no cierran el "
                    f"subtotal (subtotal hoja = {money(esp)}, acumulado municipios = {money(acum)})")
            resultados.append((rec, dn, vec, j - i))
            depto_sum = depto_sum.add(vec, fill_value=0.0)
            i = j + 1
            n_deptos += 1
        # Cierre del bloque: suma de departamentos igual a la fila del recaudador
        dif = float((depto_sum - rec_vec).abs().max())
        check(dif <= MATCH_EPS, f"Bloque {rec}: suma de deptos == fila recaudador (anti doble-conteo)",
              f"n_deptos={n_deptos}, max|dif|={dif:.6f}")

    print(f"    filas (superficie, depto): {len(resultados)}")
    return resultados


# ── Agregación y construcción de tablas ──────────────────────────────────────

def construir_tablas(D, jerarquia):
    """Construye las tablas de recaudo segmentado por departamento y totales por recaudador.

    Clasifica cada producto en Frutas, Hortalizas u Otros, suma los importes
    correspondientes a cada departamento y compara los resultados contra los
    totales oficiales de la tabla pivote.

    Args:
        D (dict): Insumos del archivo de proyecciones.
        jerarquia (list[tuple]): Estructura jerárquica procesada por `parsear_jerarquia()`.

    Returns:
        dict: Diccionario con la tabla detallada por departamento ('seg'),
            la tabla de totales por superficie ('totales') e indicadores de diagnóstico.
    """
    print("[6] Clasificacion exacta de productos y agregacion Frutas/Hortalizas/Otros...")
    cat_map = D["cat_map"]
    prod_pos = D["prod_pos"]
    tg_col = D["tg_col"]

    # Clasificacion exacta de cada producto en un grupo
    prod_class = {}
    for h in prod_pos:
        prod_class[h] = clasificar(h, cat_map)[0]
    conteo = {"FRUTAS": 0, "HORTALIZAS": 0, "NO_IDENTIFICADO": 0}
    for c in prod_class.values():
        conteo[c] += 1
    check(sum(conteo.values()) == len(prod_pos),
          "Cada producto cae en exactamente un bucket (clasificacion exacta)",
          f"{len(prod_pos)} productos: {conteo['FRUTAS']} FRUTAS, "
          f"{conteo['HORTALIZAS']} HORTALIZAS, {conteo['NO_IDENTIFICADO']} OTROS")

    # Agregacion por combinacion de superficie y departamento
    filas = []
    max_dif_fho = 0.0
    fallos_fho = []
    negativos = []
    for rec, dn, vec, _n_muni in jerarquia:
        f = h = o = 0.0
        for prod, posiciones in prod_pos.items():
            v = sum(float(vec[p]) for p in posiciones)
            if v == 0:
                continue
            if v < 0:
                negativos.append((rec, depto_display(dn), prod, v))
            c = prod_class[prod]
            if c == "FRUTAS":
                f += v
            elif c == "HORTALIZAS":
                h += v
            else:
                o += v
        tg = float(vec[tg_col])
        dif = abs(f + h + o - tg)
        max_dif_fho = max(max_dif_fho, dif)
        # Tolerancia de máximo $1 peso por redondeo
        if dif > TOL_1:
            fallos_fho.append((rec, depto_display(dn), f + h + o, tg))
        filas.append({"Superficie": rec, "Departamento": depto_display(dn),
                      "Frutas": f, "Hortalizas": h, "Otros": o, "Total_General": tg})

    seg = pd.DataFrame(filas)
    orden_rec = {r: i for i, r in enumerate(RECAUDADORES)}
    seg["_orden"] = seg["Superficie"].map(orden_rec)
    seg = seg.sort_values(["_orden"], kind="stable").drop(columns="_orden").reset_index(drop=True)

    # Totales consolidados por superficie con comparacion frente al pivote
    filas_t = []
    for r in RECAUDADORES:
        sub = seg[seg["Superficie"] == r]
        tg = float(sub["Total_General"].sum())
        filas_t.append({"Superficie": r,
                        "Frutas": float(sub["Frutas"].sum()),
                        "Hortalizas": float(sub["Hortalizas"].sum()),
                        "Otros": float(sub["Otros"].sum()),
                        "Total_General": tg,
                        "Total_Pivot_Hoja": D["piv"][r],
                        "Delta": tg - D["piv"][r]})
    totales = pd.DataFrame(filas_t)

    # Detalle de productos no identificados (Otros)
    otros = {}
    for rec, dn, vec, _n_muni in jerarquia:
        for prod, posiciones in prod_pos.items():
            if prod_class[prod] != "NO_IDENTIFICADO":
                continue
            v = sum(float(vec[p]) for p in posiciones)
            if v == 0:
                continue
            otros.setdefault(prod, {}).setdefault(rec, 0.0)
            otros[prod][rec] += v

    # Diagnostico comparativo: coincidencia exacta frente a palabras clave
    trampas, coincidencias = [], []
    for prod in prod_class:
        lk = linea_keyword(prod)
        if lk == "":
            continue
        if lk == prod_class[prod]:
            coincidencias.append(prod)
        else:
            trampas.append((prod, prod_class[prod], lk))

    return {"seg": seg, "totales": totales, "otros": otros, "prod_class": prod_class,
            "conteo": conteo, "trampas": trampas, "coincidencias": coincidencias,
            "negativos": negativos, "max_dif_fho": max_dif_fho, "fallos_fho": fallos_fho}


# ── Validaciones contables ───────────────────────────────────────────────────

def validar(D, T):
    """Verifica que las tablas cumplan todas las reglas de cuadre y tolerancias monetarias.

    Comprueba que la suma de Frutas, Hortalizas y Otros iguale el total de cada fila
    (con una tolerancia máxima de $1 peso por redondeo), que los totales por superficie
    coincidan con la tabla pivote y que el gran total nacional cuadre con la cifra oficial.

    Args:
        D (dict): Insumos del archivo original.
        T (dict): Tablas y agregaciones calculadas por `construir_tablas()`.

    Raises:
        ValueError: Si alguna prueba de validación excede la tolerancia permitida.
    """
    print("\nVALIDACIONES (fail loudly, tolerancia ±$1):")
    seg = T["seg"]
    totales = T["totales"]

    # Validacion por fila: tolerancia maxima de $1 peso por redondeo
    check(not T["fallos_fho"],
          f"Las {len(seg)} filas (superficie x depto): Frutas + Hortalizas + Otros == Total_General",
          f"max|dif| = {T['max_dif_fho']:.4f}"
          + (f"; filas que no cierran: {T['fallos_fho']}" if T["fallos_fho"] else ""))

    for _, r in totales.iterrows():
        check(abs(r["Delta"]) <= TOL_1,
              f"{r['Superficie']}: Total_General == total del pivote de la hoja",
              f"tabla={money(r['Total_General'])} vs pivote={money(r['Total_Pivot_Hoja'])}, "
              f"delta={r['Delta']:+.4f}")

    suma = float(seg["Total_General"].sum())
    check(abs(suma - D["piv_total"]) <= TOL_1,
          "Gran total == 'Total general' del pivote de la hoja",
          f"tabla={money(suma)} vs pivote={money(D['piv_total'])}")

    check(abs(suma - GS_ORIG_2027_TOTAL) <= TOL_1,
          "Gran total == GS_ORIG_2027_TOTAL (constante Fase 1a)",
          f"tabla={money(suma)} vs constante={money(GS_ORIG_2027_TOTAL)} "
          f"(dif {suma - GS_ORIG_2027_TOTAL:+.2f})")

    # Verificacion adicional contra la columna 2027 de la matriz general
    mat = pd.read_excel(D["path"], sheet_name=sheet_by_norm(D["xl"], "PROYECCION ORIGEN GS"))
    mat.columns = [norm(c) for c in mat.columns]
    c27 = [c for c in mat.columns if "2027" in c and c not in ("CONCEPTO", "DEPARTAMENTO", "PERIODO")]
    if len(c27) != 1:
        raise ValueError(f"Matriz PROYECCION ORIGEN GS: {len(c27)} columnas 2027: {c27}")
    v27 = float(pd.to_numeric(mat[c27[0]], errors="coerce").fillna(0.0).sum())
    check(abs(v27 - suma) <= TOL_1,
          f"Cross-check extra: matriz origen GS 2027 ('{c27[0]}') == gran total",
          f"matriz={money(v27)} vs tabla={money(suma)}")

    # Verificacion de clasificacion contra el mapeo de productos de la Fase 1a
    if D["csv_map"] is not None:
        difs = [(p, T["prod_class"][p], D["csv_map"].get(p))
                for p in T["prod_class"] if p in D["csv_map"] and D["csv_map"][p] != T["prod_class"][p]]
        faltan = [p for p in T["prod_class"] if p not in D["csv_map"]]
        check(len(difs) == 0, "Clasificacion == mapeo Fase 1a (gs_mapeo_productos.csv)",
              f"{len(difs)} diferencias" + (f": {difs}" if difs else ""))
        check(len(faltan) == 0, "Productos 2027 cubiertos por el mapeo Fase 1a",
              f"solo en hoja 2027: {faltan}" if faltan else "todos cubiertos")
        solo_csv = sorted(set(D["csv_map"]) - set(T["prod_class"]))
        print(f"    NOTA: {len(solo_csv)} productos del mapeo Fase 1a no aparecen en la hoja "
              f"2027 (solo existen en los detalles 2021-2025).")
    else:
        print("    NOTA: cross-check Fase 1a omitido (CSV no presente).")

    # Reporte de diagnostico sobre trampas de texto evitadas
    print(f"\n[TRAMPAS DE SUBSTRING] clasificacion EXACTA vs palabras clave del modelo:")
    print(f"    coincidencias correctas por keyword: {len(T['coincidencias'])} productos")
    for p, real, kw in T["trampas"]:
        print(f"    TRAMPA EVITADA: {p}: clasificacion exacta = {real}; "
              f"substring la mandaria a {kw}  ({NOTAS_ESPECIALES.get(p, '')})")


# ── Resumen de consola ───────────────────────────────────────────────────────

def resumen(D, T):
    """Imprime en consola el resumen de resultados, cifras consolidadas y notas de calidad.

    Presenta el total de recaudo por superficie para Frutas, Hortalizas y Otros,
    el desglose de productos clasificados como Otros y las observaciones sobre
    casos especiales territoriales.

    Args:
        D (dict): Insumos base leídos desde Excel.
        T (dict): Tablas de resultados y diagnósticos.
    """
    seg = T["seg"]
    totales = T["totales"]

    print("\n" + "=" * 100)
    print("RESUMEN — SEGMENTACION DEL RECAUDO ORIGEN GS 2027")
    print("=" * 100)

    print(f"\n[TOTAL POR SUPERFICIE] Frutas / Hortalizas / Otros / Total (COP), n_deptos:")
    for r in RECAUDADORES:
        row = totales[totales["Superficie"] == r].iloc[0]
        sub = seg[seg["Superficie"] == r]
        pct_o = row["Otros"] / row["Total_General"] * 100 if row["Total_General"] else 0.0
        print(f"  {r:10s} F={money(row['Frutas']):>18s}  H={money(row['Hortalizas']):>18s}  "
              f"O={money(row['Otros']):>16s} ({pct_o:5.2f}%)  TG={money(row['Total_General']):>18s}  "
              f"n_deptos={len(sub):2d}  delta_pivot={row['Delta']:+.4f}")
    t = totales[["Frutas", "Hortalizas", "Otros", "Total_General"]].sum()
    print(f"  {'TOTAL':10s} F={money(t['Frutas']):>18s}  H={money(t['Hortalizas']):>18s}  "
              f"O={money(t['Otros']):>16s} ({t['Otros'] / t['Total_General'] * 100:5.2f}%)  "
              f"TG={money(t['Total_General']):>18s}")

    print(f"\n[GRAN TOTAL] tabla={money(t['Total_General'])} | pivote hoja={money(D['piv_total'])} | "
          f"constante GS_ORIG_2027_TOTAL={money(GS_ORIG_2027_TOTAL)}")

    print("\n[DEPARTAMENTOS POR GS] (detalle completo en gs_segmentacion_2027.csv):")
    for r in RECAUDADORES:
        deptos = seg[seg["Superficie"] == r]["Departamento"].tolist()
        print(f"  {r:10s} ({len(deptos)}): {', '.join(deptos)}")

    print("\n[OTROS — ENUMERACION EXHAUSTIVA] (fuera de los grupos de frutas y hortalizas; nada se esconde):")
    total_otros = 0.0
    for prod, por_rec in T["otros"].items():
        gran = sum(por_rec.values())
        total_otros += gran
        print(f"  {prod}: TOTAL={money(gran)}")
        for r in RECAUDADORES:
            if r in por_rec:
                print(f"      {r:10s}: {money(por_rec[r]):>18s}")
    print(f"  TOTAL OTROS: {money(total_otros)} = "
          f"{total_otros / t['Total_General'] * 100:.2f}% del recaudo origen GS 2027")

    print("\n[NOTAS DE CALIDAD / ESTRUCTURA]")
    notas = [
        "BOGOTA se conserva como fila propia por GS (NO se consolida en CUNDINAMARCA): "
        "esa consolidacion es la etapa 0 del modelo, no de este script.",
        "URABA aparece como fila propia (sub-region) en EXITO, JMARTINS y OLIMPICA: "
        "el modelo la consolida en ANTIOQUIA en su etapa 0.",
        "GUAJIRA (forma corta en la hoja, CORBETA y OLIMPICA) se muestra como LA GUAJIRA "
        "(solo normalizacion de nombre, sin consolidar).",
        "SAN ANDRES (EXITO, D1, OLIMPICA) se mantiene visible pero esta FUERA de los 27 "
        "departamentos del modelo (EXCLUDED_ISLAS, criterio Fase 1a).",
        "El orden de deptos de la hoja NO es alfabetico consistente (EXITO: CALDAS antes de "
        "CAUCA; CENCOSUD al reves): el parseo usa cierre por suma de subtotales, no orden.",
        "Municipios con nombre de departamento consumidos como hijos (anti doble-conteo): "
        "BOYACA (depto BOYACA), BOLIVAR (depto VALLE), CORDOBA (depto QUINDIO, negativo), "
        "SAN ANDRES (depto SAN ANDRES), BOGOTA D.C. (depto BOGOTA).",
        f"Celdas negativas (reversales/ajustes) en el nivel depto: {len(T['negativos'])} "
        f"(mayoria OLIMPICA); se conservan con signo en los CSV.",
        f"Columnas sin encabezado ({D['unnamed']}) con celdas sueltas de borrador "
        "(62.0B, 6.47B, etc.): fuera de la tabla, excluidas por construction.",
        "El subtotal hoja difiere de la suma exacta de municipios por < $0.005 en algunos "
        "grupos (ruido de redondeo del archivo, ej. QUINDIO de OLIMPICA).",
        "La clasificacion es EXACTA (hoja Categorias + tabla MANUAL Fase 1a): las trampas "
        "de substring (ESPINACA contiene PINA, TOMATE TAMARILLO contiene TOMATE) no aplican.",
    ]
    for n in notas:
        print(f"  - {n}")

    if T["negativos"]:
        print("\n[CELDAS NEGATIVAS] (producto, valor):")
        for rec, dn, prod, v in T["negativos"]:
            print(f"    {rec:10s} {dn:18s} {prod:25s} {money(v)}")


# ── Punto de entrada ─────────────────────────────────────────────────────────

def main():
    """Ejecuta el flujo completo de segmentación del recaudo origen de Grandes Superficies.

    Coordina la lectura de insumos, el análisis de la jerarquía territorial,
    la clasificación de productos, las validaciones de cuadre monetario y
    la exportación de resultados a formatos CSV y Excel.
    """
    D = cargar()
    jerarquia = parsear_jerarquia(D)
    T = construir_tablas(D, jerarquia)
    validar(D, T)
    resumen(D, T)

    # Solo despues de pasar TODAS las validaciones se escriben las salidas
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    seg_csv = OUT_DIR / "gs_segmentacion_2027.csv"
    tot_csv = OUT_DIR / "gs_segmentacion_totales_2027.csv"
    T["seg"].to_csv(seg_csv, index=False, encoding="utf-8-sig")
    T["totales"].to_csv(tot_csv, index=False, encoding="utf-8-sig")
    print(f"\n[OK] Salidas escritas en {OUT_DIR}")
    print(f"  {seg_csv.name}  ({len(T['seg'])} filas: superficie x departamento)")
    print(f"  {tot_csv.name}  ({len(T['totales'])} filas: totales por superficie + pivote)")

    # Libro xlsx espejo con ambas tablas
    xlsx_path = OUT_DIR / "gs_segmentacion_2027.xlsx"
    try:
        with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
            T["seg"].to_excel(writer, sheet_name="Detalle GS-Depto", index=False)
            T["totales"].to_excel(writer, sheet_name="Totales GS", index=False)
        print(f"  {xlsx_path.name}  (hojas 'Detalle GS-Depto' y 'Totales GS')")
    except PermissionError:
        print(f"  [WARN] No se pudo escribir {xlsx_path.name} (abierto/bloqueado): "
              f"cierrelo y re-corra el script; los CSV ya quedaron escritos.")


if __name__ == "__main__":
    try:
        main()
    except PermissionError as e:
        print(f"\nERROR: no se pudo leer un archivo (¿abierto en Excel?): {e}")
        print("Cierre el archivo e intente de nuevo.")
        sys.exit(1)
