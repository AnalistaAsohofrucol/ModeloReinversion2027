# -*- coding: utf-8 -*-
"""
Fase 1a — Analisis (SIN tocar produccion) de la correccion domicilio -> origen
del recaudo de grandes superficies (GS) sobre la base del piso legal 50% de 2027.

CONTEXTO: el piso legal (Etapa 3a de la cascada) es 0.5 x Recaudo_2027 por
departamento, donde el recaudo es por DOMICILIO fiscal
(data/Data_Parametros_2027.xlsx, hoja 'Proyeccion_Recaudo', total oficial
62.078.637.796). Las cadenas GS pagan donde tienen su sede fiscal, concentrando
la base del piso en 3 departamentos-sede (CUNDINAMARCA incl. Bogota, ANTIOQUIA,
ATLANTICO) en contra de los departamentos productores. Este script cuantifica
la correccion domicilio -> origen con los datos GS reales, en DOS variantes;
la decision final es de la Junta (Fase 2), el pipeline NO se modifica.

FUENTES (data/Proyección CFH 2027.xlsx):
  - 'PROYECCIÓN DOMICILIO GS': recaudador x depto-sede x mes; 2021-2025 efectivo
    + 2026-2027 proyeccion (se suman los 12 meses por anio).
  - 'PROYECCIÓN ORIGEN GS': recaudador x depto; 2021-2025 reportado +
    2026-2027 proyeccion (origen ATRIBUIDO por el recaudador).
  - 'RECAUDO ORIGEN GS 2021'..'2025' y 'PROYECCIÓN ORIGEN GS 2027': detalle por
    producto (nivel fila de recaudador) — base del mapeo producto -> linea.
  - 'Categorias_Frutas_Hortalizas': clasificacion producto -> FRUTA/HORTALIZA/OTRO
    provista por el propio archivo (equivale al listado 2027).
  - 'GS_Origen_Segmentada_2027': pivote FRUTA/HORTALIZA/OTRO por recaudador
    (cross-check del mapeo).

VARIANTES (ambas zero-sum sobre la base oficial):
  A (correccion completa, pro-rata por recaudador): el vector de origen 2027 de
     cada recaudador se escala hasta su PROPIO total de domicilio GS (suma por
     recaudador = su domicilio). MAKRO reporta MAS origen que domicilio y se
     escala hacia ABAJO hasta su domicilio (documentado). Base corregida =
     Recaudo_oficial - GS_dom + GS_orig_A.
  B (conservadora, solo lo documentado): solo se mueve el origen ATRIBUIDO
     (6.472.459.651); el gap no atribuido (2.893.479.328) permanece en los
     departamentos-sede, pro-rata a su domicilio GS. Base corregida =
     Recaudo_oficial - remocion_B + GS_orig_atribuido.

Para la formulacion matematica detallada, ecuaciones y tolerancias, consultar:
docs/scripts/metodologia_variantes_a_b_gs.md.

UNIVERSO: 27 departamentos del modelo (t5 C7 del 2026-09-29) + fila SAN ANDRES
marcada fuera de universo: el total oficial 62.078.637.796 INCLUYE el recaudo
de San Andres (107.276.076), que la cascada excluye (EXCLUDED_ISLAS). Sin esa
fila la base no cierra contra el total oficial. Consolidaciones de la cascada:
BOGOTA -> CUNDINAMARCA y URABA -> ANTIOQUIA (src/parametros_2027.cargar_recaudo_2027).

SALIDAS (data/results/analisis_gs/, CSV utf-8-sig):
  - gs_serie_anual.csv: serie multianual consolidada por departamento.
  - gs_serie_recaudador.csv: serie multianual agregada por recaudador.
  - gs_mapeo_productos.csv: inventario de clasificacion de productos a
    frutas/hortalizas.
  - gs_correccion_2027.csv: recaudo base y pisos del 50% corregidos
    (Variantes A y B).
  - gs_impacto_2027.csv: simulacion del impacto en la asignacion final de
    recursos.

Las columnas *_aprox de gs_impacto_2027.csv simulan la Etapa 3 (piso + equidad
con share_modelo de la corrida C7); los numeros definitivos salen de una corrida
real de Fase 2. Todo se valida antes de escribir archivos (fail loudly).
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
from src.parametros_2027 import cargar_recaudo_2027  # noqa: E402
from src.config import (  # noqa: E402
    RECAUDO_2027_TOTAL,
    RECAUDO_2027_SHEET,
    PNFH_REMANENTE_2027,
)

# ── Constantes de validacion (tolerancias en COP) ─────────────────────────────
# RECAUDO_2027_TOTAL y PNFH_REMANENTE_2027 se importan de src/config.py
# (fuente unica de verdad; antes estaban re-declaradas aqui con valores
# obsoletos de una version anterior de la bolsa).
PISO_50_TOTAL = 31_039_318_898
GS_DOM_2027_TOTAL = 9_365_938_979
GS_ORIG_2027_TOTAL = 6_472_459_651
TOL_1 = 1.0
TOL_2M = 2_000_000.0

YEARS = list(range(2021, 2028))
PISO_FRACCION = 0.50

DATA_DIR = REPO_ROOT / "data"
OUT_DIR = DATA_DIR / "results" / "analisis_gs"
T5_PATH = DATA_DIR / "results" / "evidencia" / "t5_asignacion_final_modelo.csv"

# Claves cortas y nombres completos de las 8 cadenas de Grandes Superficies analizadas
RECAUDADORES = ["EXITO", "OLIMPICA", "JMARTINS", "D1", "CENCOSUD", "CORBETA", "PRICESMART", "MAKRO"]
FULL_REC_NAMES = {
    "ALMACENES EXITO S.A.", "CENCOSUD COLOMBIA S.A.",
    "COLOMBIANA DE COMERCIO SA SIGLAS CORBETA SA Y/O ALKOSTO SA", "D1 S A S",
    "JERONIMO MARTINS COLOMBIA S.A.S.", "MAKRO SUPERMAYORISTA S A S",
    "PRICESMART COLOMBIA S.A.S.", "SUPERTIENDAS Y DROGUERIAS OLIMPICA S.A.",
}

# Consolidaciones sobre clean_depto_name (la funcion ya mapea NORTE SANTANDER
# y VALLE; estas completan el universo canonico del modelo)
CONS_DEPTO = {"BOGOTA": "CUNDINAMARCA", "URABA": "ANTIOQUIA", "GUAJIRA": "LA GUAJIRA"}

# Palabras clave del modelo (replicacion exacta de structural_split en
# src/wrangling.py, aplicada sobre nombres normalizados sin acentos)
FRUTAS_KW = ["AGUACATE HASS", "PLATANO", "AGUACATE", "LIMON", "MANGO", "ARANDANO",
             "GULUPA", "NARANJA", "TOMATE DE ARBOL", "PIÑA", "PIA", "FRESA", "MARACUYA",
             "PAPAYA", "UCHUVA", "LIMA TAHITI"]
HORT_KW = ["TOMATE", "LECHUGA", "CEBOLLA DE BULBO", "ZANAHORIA",
           "CHAMPINONES", "CHAMPIONES", "HONGOS", "CEBOLLA DE RAMA", "PIMENTON"]

# Mapeo explicito para productos NO cubiertos por la hoja
# 'Categorias_Frutas_Hortalizas' (solo aparecen en los detalles 2021-2025).
# Clave = nombre normalizado (mayusculas, sin acentos, N/Ñ unificada).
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
    "PAPA": ("NO_IDENTIFICADO", "manual: tuberculo, fuera del universo frutas/hortalizas"),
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

# Casos particulares con trampas de texto en la coincidencia de palabras clave simples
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


# ── Helpers ──────────────────────────────────────────────────────────────────

def strip_accents(text):
    """Elimina marcas diacriticas y acentos de una cadena de texto.

    Args:
        text (Any): Texto o valor convertible a cadena.

    Returns:
        str: Cadena en formato ASCII sin tildes ni acentos.
    """
    s = unicodedata.normalize("NFD", str(text))
    return "".join(c for c in s if not unicodedata.combining(c))


def norm(text):
    """Normaliza un texto a mayusculas, sin acentos y sin espacios sobrantes.

    Args:
        text (Any): Texto o valor convertible a cadena.

    Returns:
        str: Texto normalizado en mayusculas y limpio.
    """
    return strip_accents(text).upper().strip()


def canon(raw):
    """Estandariza el nombre de un departamento al formato canonico del modelo.

    Aplica la limpieza estandar de nombres y mapea casos particulares como
    Bogota a Cundinamarca, Uraba a Antioquia y Guajira a La Guajira.

    Args:
        raw (Any): Nombre original o sin procesar del departamento.

    Returns:
        str: Nombre canonico del departamento.
    """
    t = strip_accents(clean_depto_name(raw))
    return CONS_DEPTO.get(t, t)


def rec_key(name):
    """Identifica la clave corta de un recaudador de Grandes Superficies.

    Busca coincidencias con las 8 cadenas principales (Exito, Olimpica,
    D1, Jeronimo Martins, Cencosud, Corbeta, PriceSmart y Makro).

    Args:
        name (str): Razon social o nombre del recaudador.

    Returns:
        str | None: Clave corta identificada o None si no coincide.
    """
    n = " ".join(norm(name).split())
    for k in ("EXITO", "OLIMPICA", "JERONIMO", "CENCOSUD", "CORBETA", "PRICESMART", "MAKRO", "D1"):
        if k in n:
            return {"JERONIMO": "JMARTINS"}.get(k, k)
    return None


def money(x):
    """Formatea un valor numerico como cifra monetaria con dos decimales.

    Args:
        x (float | int): Valor numerico a formatear.

    Returns:
        str: Cadena formateada con separadores de miles y dos decimales.
    """
    return f"{x:,.2f}"


def money0(x):
    """Formatea un valor numerico como cifra monetaria entera sin decimales.

    Args:
        x (float | int): Valor numerico a formatear.

    Returns:
        str: Cadena formateada con separadores de miles sin decimales.
    """
    return f"{x:,.0f}"


def check(cond, label, detail=""):
    """Verifica el cumplimiento de una condicion critica de balance o consistencia.

    Args:
        cond (bool): Condicion logica a evaluar.
        label (str): Descripcion breve de la validacion.
        detail (str, optional): Detalle numerico o contextual adicional.

    Raises:
        AssertionError: Si la condicion evaluada es falsa.
    """
    status = "PASS" if cond else "FAIL"
    print(f"  [{status}] {label}" + (f"  ->  {detail}" if detail else ""))
    if not cond:
        raise AssertionError(f"VALIDACION FALLIDA: {label}  ->  {detail}")


def find_xlsx(folder, target_ascii):
    """Localiza un archivo Excel en una carpeta comparando nombres normalizados.

    Args:
        folder (Path | str): Ruta del directorio de busqueda.
        target_ascii (str): Nombre esperado del archivo.

    Returns:
        Path: Ruta absoluta al archivo encontrado.

    Raises:
        FileNotFoundError: Si no se encuentra ningun archivo que coincida.
    """
    for p in Path(folder).glob("*.xlsx"):
        if norm(p.name) == norm(target_ascii):
            return p
    raise FileNotFoundError(f"No se encontro {target_ascii} en {folder}")


def sheet_by_norm(xl, pattern_ascii):
    """Busca y retorna el nombre exacto de una hoja en un Excel mediante normalizacion.

    Args:
        xl (pd.ExcelFile): Objeto con el libro Excel abierto.
        pattern_ascii (str): Patron del nombre de la hoja a buscar.

    Returns:
        str: Nombre real de la hoja coincidente en el libro.

    Raises:
        ValueError: Si no se encuentra la hoja o hay multiples coincidencias.
    """
    hits = [s for s in xl.sheet_names if norm(s) == norm(pattern_ascii)]
    if len(hits) != 1:
        raise ValueError(f"Hoja {pattern_ascii!r}: {len(hits)} coincidencias en {xl.sheet_names}")
    return hits[0]


def linea_keyword(nombre_key):
    """Determina la linea de producto mediante palabras clave del modelo.

    Replica la logica de separacion estructural de productos en frutas u
    hortalizas segun terminos clave especificos.

    Args:
        nombre_key (str): Nombre normalizado del producto.

    Returns:
        str: 'FRUTAS', 'HORTALIZAS' o cadena vacia si no coincide.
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


# ── Carga de fuentes ─────────────────────────────────────────────────────────

def load_all():
    """Carga y consolida todas las fuentes de datos necesarias para el analisis.

    Lee los libros de proyeccion de Grandes Superficies, matrices de domicilio
    y origen, clasificaciones de productos, recaudo oficial de 2027 y resultados
    previos de referencia del modelo.

    Returns:
        dict: Diccionario estructurado con DataFrames, series y metadatos de las fuentes.

    Raises:
        ValueError: Si falta alguna hoja, columna requerida o encabezado de pivote.
    """
    print("=" * 100)
    print("FASE 1a — ANALISIS GS (GRANDES SUPERFICIES): CORRECCION DOMICILIO -> ORIGEN, 2027")
    print("(analisis independiente; NO modifica el pipeline de produccion)")
    print("=" * 100)

    cfh_path = find_xlsx(DATA_DIR, "Proyeccion CFH 2027.xlsx")
    print(f"[1] Fuente GS: {norm(cfh_path.name)}")
    xl = pd.ExcelFile(cfh_path)

    # Categorias provistas directamente en el libro fuente
    cat = pd.read_excel(cfh_path, sheet_name=sheet_by_norm(xl, "Categorias_Frutas_Hortalizas"), header=0)
    cat_map = {norm(r.iloc[0]): strip_accents(str(r.iloc[1])).upper().strip() for _, r in cat.iterrows()}

    # Pivote de control cruzado por recaudador. Versiones del libro CFH:
    #  - 'GS_Origen_Segmentada_2027': pivote FRUTA/HORTALIZA/OTRO (versión anterior)
    #  - 'Total_GS_2027_Origen': pivote con el total por recaudador (versión vigente,
    #    la misma ancla que usa segmentacion_gs_2027.py)
    nombres_norm = {norm(s) for s in xl.sheet_names}
    hoja_piv = next((h for h in ("GS_Origen_Segmentada_2027", "Total_GS_2027_Origen")
                     if norm(h) in nombres_norm), None)
    if hoja_piv is None:
        raise ValueError("No se encontro la hoja pivote 'GS_Origen_Segmentada_2027' ni "
                         f"'Total_GS_2027_Origen' en {cfh_path.name}: {xl.sheet_names}")
    print(f"    Pivote de control: '{hoja_piv}'")
    piv_raw = pd.read_excel(cfh_path, sheet_name=sheet_by_norm(xl, hoja_piv), header=None)
    hdr_idx = None
    for i in range(len(piv_raw)):
        if norm(piv_raw.iloc[i, 0]) == "ETIQUETAS DE FILA":
            hdr_idx = i
            break
    if hdr_idx is None:
        raise ValueError(f"Pivote {hoja_piv}: no se encontro la fila de encabezados")
    piv = piv_raw.iloc[hdr_idx + 1:, :].copy()
    piv.columns = [norm(c) for c in piv_raw.iloc[hdr_idx, :].tolist()]
    piv["_rec"] = piv.iloc[:, 0].map(rec_key)
    piv = piv[piv["_rec"].notna()].copy().set_index("_rec")
    if {"FRUTA", "HORTALIZA", "OTRO"} <= set(piv.columns):
        pivot_fruta = piv["FRUTA"].astype(float)
        pivot_horta = piv["HORTALIZA"].astype(float)
        pivot_otro = piv["OTRO"].astype(float)
        pivot_total = pivot_fruta + pivot_horta + pivot_otro
    else:
        col_suma = [c for c in piv.columns if str(c).startswith("SUMA DE")]
        if len(col_suma) != 1:
            raise ValueError(f"Pivote {hoja_piv}: no se encontro una unica columna 'Suma de ...'")
        pivot_total = pd.to_numeric(piv[col_suma[0]], errors="coerce").astype(float)
        pivot_fruta = pivot_horta = pivot_otro = None
    faltan_rec = sorted(set(RECAUDADORES) - set(pivot_total.index))
    if faltan_rec:
        raise ValueError(f"Pivote {hoja_piv}: faltan recaudadores {faltan_rec}")

    # Matrices de recaudo por domicilio y origen atribuido
    dom, dom_y = parse_matrix(xl, cfh_path, "PROYECCION DOMICILIO GS")
    org, org_y = parse_matrix(xl, cfh_path, "PROYECCION ORIGEN GS")

    # Detalles por producto (2021-2025 y 2027) a nivel de fila de recaudador
    print("[2] Detalles GS por producto (hojas RECAUDO/PROYECCION ORIGEN GS 2021-2025 y 2027)...")
    detail_sheets = [f"RECAUDO ORIGEN GS {y}" for y in (2021, 2022, 2023, 2024, 2025)] + ["PROYECCION ORIGEN GS 2027"]
    prod_vals, raw_variants, sheet_rec_totals, seg2027 = {}, {}, {}, {}
    for pat in detail_sheets:
        leer_detalle(xl, cfh_path, pat, prod_vals, raw_variants, sheet_rec_totals, seg2027, cat_map)

    # Base oficial (Data_Parametros_2027, hoja Proyeccion_Recaudo) — misma
    # lectura de la cascada (src/parametros_2027.cargar_recaudo_2027)
    print("[3] Base oficial del piso (Data_Parametros_2027.xlsx / Proyeccion_Recaudo)...")
    # Fase 1a parte de la base oficial SIN corregir (domicilio puro). Desde el
    # 14-oct-2026 la cascada lee 'Proyeccion_Recaudo_GS_C', por eso se fija la hoja.
    recaudo_raw = cargar_recaudo_2027(hoja="Proyeccion_Recaudo")
    recaudo_of = pd.Series(0.0, index=[canon(d) for d in recaudo_raw["Departamento"]])
    for _, r in recaudo_raw.iterrows():
        recaudo_of[canon(r["Departamento"])] = float(r["Recaudo_2027"])

    # Reconstruccion desde 'Proyección Domicilio 2027' (validacion anti doble-conteo)
    print("[4] Reconstruccion de la base oficial desde 'Proyeccion Domicilio 2027'...")
    reconstruccion = reconstruir_base(xl, cfh_path)

    # Evidencia C7: asignacion oficial de referencia (corrida fresca 2026-09-29)
    print("[5] Evidencia C7 (t5_asignacion_final_modelo.csv)...")
    t5 = pd.read_csv(T5_PATH, encoding="utf-8-sig")
    cols_t5 = ["Departamento", "Recaudo_2027", "Piso_Legal_50", "share_modelo",
               "Fito_Asignado", "Proyectos_Asignado", "Otros_Alianzas",
               "PNFH_Piso", "PNFH_Equidad", "PNFH_Fomento", "PNFH_Total", "Total_Recibido"]
    faltan = [c for c in cols_t5 if c not in t5.columns]
    if faltan:
        raise ValueError(f"t5 no contiene las columnas {faltan}")

    return {
        "xl": xl, "cfh": cfh_path, "cat_map": cat_map,
        "pivot": {"FRUTA": pivot_fruta, "HORTALIZA": pivot_horta, "OTRO": pivot_otro,
                  "TOTAL": pivot_total, "hoja": hoja_piv},
        "dom": dom, "dom_y": dom_y, "org": org, "org_y": org_y,
        "prod_vals": prod_vals, "raw_variants": raw_variants,
        "sheet_rec_totals": sheet_rec_totals, "seg2027": seg2027,
        "recaudo_of": recaudo_of, "reconstruccion": reconstruccion, "t5": t5,
    }


def parse_matrix(xl, path, pattern_ascii):
    """Procesa una matriz multianual de recaudo de Grandes Superficies (domicilio u origen).

    Estandariza los nombres de columnas por anio (2021-2027), completa celdas
    combinadas y normaliza recaudadores y departamentos.

    Args:
        xl (pd.ExcelFile): Objeto con el libro Excel abierto.
        path (Path | str): Ruta al archivo de datos.
        pattern_ascii (str): Patron del nombre de la hoja a procesar.

    Returns:
        tuple[pd.DataFrame, dict[int, str]]: DataFrame estructurado y diccionario
            con la columna asignada a cada anio.

    Raises:
        ValueError: Si no se encuentra exactamente una columna por anio o si
            existen recaudadores no reconocidos.
    """
    df = pd.read_excel(path, sheet_name=sheet_by_norm(xl, pattern_ascii))
    df.columns = [norm(c) for c in df.columns]
    rec_col = df.columns[0]
    year_cols = {}
    for y in YEARS:
        hits = [c for c in df.columns if str(y) in c and c not in (rec_col, "DEPARTAMENTO", "PERIODO")]
        if len(hits) != 1:
            raise ValueError(f"{pattern_ascii}: {len(hits)} columnas para {y}: {hits}")
        year_cols[y] = hits[0]
    df[rec_col] = df[rec_col].ffill()
    df["DEPARTAMENTO"] = df["DEPARTAMENTO"].ffill()
    df["_rec"] = df[rec_col].map(rec_key)
    if df["_rec"].isna().any():
        raise ValueError(f"{pattern_ascii}: recaudador sin clave: {df.loc[df['_rec'].isna(), rec_col].unique()}")
    matched = {" ".join(norm(v).split()) for v in df[rec_col].unique()}
    desconocidos = matched - FULL_REC_NAMES
    if desconocidos:
        raise ValueError(f"{pattern_ascii}: posible colision de recaudador: {desconocidos}")
    df["_depto"] = df["DEPARTAMENTO"].map(canon)
    for c in year_cols.values():
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0)
    return df, year_cols


def leer_detalle(xl, path, pattern_ascii, prod_vals, raw_variants, sheet_rec_totals, seg2027, cat_map):
    """Lee una hoja de detalle por producto agregando unicamente la fila de cada recaudador.

    La jerarquia de la hoja contiene recaudador -> depto -> municipio con subtotales
    en cada nivel. Para evitar el triple conteo, solo se procesa y acumula la fila
    del recaudador (total directo del recaudador).

    Args:
        xl (pd.ExcelFile): Objeto con el libro de Excel abierto.
        path (Path | str): Ruta al archivo Excel de proyeccion.
        pattern_ascii (str): Nombre o patron de la hoja a procesar.
        prod_vals (dict[str, float]): Acumulador de valores monetarios por producto.
        raw_variants (dict[str, set[str]]): Registro de variantes textuales por producto.
        sheet_rec_totals (dict[str, dict]): Metricas y totales agregados por hoja.
        seg2027 (dict[tuple[str, str], float]): Acumulador 2027 por par (recaudador, linea).
        cat_map (dict[str, str]): Mapeo de clasificacion provisto por el archivo.

    Raises:
        ValueError: Si se detecta un recaudador desconocido no registrado.
    """
    raw = pd.read_excel(path, sheet_name=sheet_by_norm(xl, pattern_ascii), header=None)
    header = [norm(c) for c in raw.iloc[0, :].tolist()]
    body = raw.iloc[1:, :]
    c0 = body.iloc[:, 0].astype(str)
    rec_mask = c0.map(lambda t: rec_key(t) is not None).values
    matched = {" ".join(norm(v).split()) for v in c0[rec_mask]}
    desconocidos = matched - FULL_REC_NAMES
    if desconocidos:
        raise ValueError(f"{pattern_ascii}: posible colision de recaudador: {desconocidos}")
    recs = c0[rec_mask].map(rec_key).tolist()

    prod_pos = {}
    for j in range(1, raw.shape[1]):
        h = header[j]
        if "TOTAL" in h or h == "NAN":
            continue
        prod_pos.setdefault(h, []).append(j)

    per_rec_total = 0.0
    per_rec_linea = {}
    for key, positions in prod_pos.items():
        total = 0.0
        for j in positions:
            col = pd.to_numeric(body.iloc[:, j], errors="coerce").fillna(0.0)
            vals = col[rec_mask]
            total += float(vals.sum())
            if "2027" in pattern_ascii:
                for r, v in zip(recs, vals.tolist()):
                    per_rec_linea.setdefault((r, clasificar(key, cat_map)[0]), 0.0)
                    per_rec_linea[(r, clasificar(key, cat_map)[0])] += v
            raw_variants.setdefault(key, set()).add(str(raw.iloc[0, j]).strip())
        prod_vals[key] = prod_vals.get(key, 0.0) + total
        per_rec_total += total
    sheet_rec_totals[pattern_ascii] = {"total": per_rec_total,
                                       "n_recs": len(recs),
                                       "n_productos": len(prod_pos)}
    if "2027" in pattern_ascii:
        for (r, linea), v in per_rec_linea.items():
            seg2027[(r, linea)] = v


def clasificar(key, cat_map):
    """Determina si un producto corresponde a frutas, hortalizas o no identificado.

    Consulta la hoja de categorias del archivo fuente y, si el producto no
    figura alli, recurre a la tabla de homologacion manual.

    Args:
        key (str): Nombre normalizado del producto en mayusculas sin acentos.
        cat_map (dict[str, str]): Diccionario de clasificacion derivado de la
            hoja Categorias_Frutas_Hortalizas.

    Returns:
        tuple[str, str]: Linea asignada ('FRUTAS', 'HORTALIZAS' o 'NO_IDENTIFICADO')
            junto con la nota justificativa del criterio aplicado.

    Raises:
        KeyError: Si el producto no se encuentra en el catalogo ni en la tabla manual.
    """
    if key in cat_map:
        linea = {"FRUTA": "FRUTAS", "HORTALIZA": "HORTALIZAS", "OTRO": "NO_IDENTIFICADO"}[cat_map[key]]
        return linea, NOTAS_ESPECIALES.get(key, NOTA_CATEGORIAS)
    if key in MANUAL:
        return MANUAL[key]
    raise KeyError(f"Producto sin clasificacion explicita: {key!r} "
                   f"(no esta en Categorias ni en la tabla MANUAL)")


def reconstruir_base(xl, path):
    """Reconstruye el recaudo oficial 2027 a partir del detalle departamental del Excel.

    Agrega exclusivamente las filas de 'DEPARTAMENTO' y 'SUB REGION', descartando
    filas de 'REGION' para evitar doble conteo entre regiones y departamentos.

    Args:
        xl (pd.ExcelFile): Objeto con el libro de Excel abierto.
        path (Path | str): Ruta al archivo de proyeccion.

    Returns:
        dict: Diccionario con la serie de recaudo por departamento, el conteo
            de filas procesadas por tipo y el total reportado en la hoja.
    """
    dp = pd.read_excel(path, sheet_name=sheet_by_norm(xl, "Proyeccion Domicilio 2027"), header=None)
    c0 = dp.iloc[:, 0].astype(str)
    depto_mask = c0.str.match("DEPARTAMENTO", na=False)
    sub_mask = c0.str.match("SUB REGI", na=False)
    region_mask = c0.str.match("REGION", na=False)
    total_row = dp[c0.str.contains("TOTAL", na=False)]
    sub = dp[sub_mask].copy()
    sub["_canon"] = sub.iloc[:, 0].map(canon)
    sub["_v"] = pd.to_numeric(sub.iloc[:, 1], errors="coerce")
    depto = dp[depto_mask].copy()
    depto["_canon"] = depto.iloc[:, 0].map(canon)
    depto["_v"] = pd.to_numeric(depto.iloc[:, 1], errors="coerce")
    serie = depto.groupby("_canon")["_v"].sum()
    for k, v in sub.groupby("_canon")["_v"].sum().items():
        serie[k] = serie.get(k, 0.0) + v
    return {
        "serie": serie, "n_depto_rows": int(depto_mask.sum()),
        "n_sub_rows": int(sub_mask.sum()), "n_region_rows": int(region_mask.sum()),
        "total_fila": float(pd.to_numeric(total_row.iloc[0, 1], errors="coerce"))
        if len(total_row) else float("nan"),
    }


# ── Validaciones ─────────────────────────────────────────────────────────────

def validar_base(D):
    """Valida la consistencia de la base de recaudo oficial de 2027.

    Verifica que la base reconstruida y la leida por la cascada cuadren con el
    total oficial nacional ($62.078.637.796 COP) con margen de hasta $1 peso por
    redondeo, y confirma la cobertura exacta de los 27 departamentos del modelo.

    Args:
        D (dict): Diccionario de fuentes cargadas devuelto por load_all.

    Raises:
        AssertionError: Si alguna de las validaciones de cuadre o completitud falla.
    """
    print("\nVALIDACIONES DE BASE (fail loudly):")
    t5 = D["t5"]
    recon = D["reconstruccion"]
    recaudo_of = D["recaudo_of"]

    check(abs(D["reconstruccion"]["serie"].sum() - RECAUDO_2027_TOTAL) <= TOL_1,
          "Base oficial reconstruida desde 'DEPARTAMENTO -' (+ 'SUB REGION - URABA')",
          f"suma={money(recon['serie'].sum())} vs {money(RECAUDO_2027_TOTAL)}")
    check(recon["n_region_rows"] == 0, "Sin filas REGION (sin doble conteo region->depto)",
          f"filas REGION={recon['n_region_rows']}, DEPARTAMENTO={recon['n_depto_rows']}, SUB REGION={recon['n_sub_rows']}")
    check(abs(recon["total_fila"] - RECAUDO_2027_TOTAL) <= TOL_1,
          "Fila 'TOTAL RECAUDO REGIONALIZADO' de la fuente coincide", money(recon["total_fila"]))
    check(abs(D["recaudo_of"].sum() - RECAUDO_2027_TOTAL) <= TOL_1,
          "cargar_recaudo_2027 (cascada) cierra el total oficial", money(recaudo_of.sum()))
    keys_recon = set(recon["serie"].index)
    keys_of = set(recaudo_of.index)
    check(keys_recon == keys_of, "Mismas claves depto en reconstruccion y cascada",
          f"solo_recon={sorted(keys_recon - keys_of)}, solo_cascada={sorted(keys_of - keys_recon)}")
    dif = (recon["serie"].reindex(keys_of).sort_index() - recaudo_of.sort_index()).abs().max()
    check(dif <= TOL_1, "Reconstruccion == cascada depto a depto", f"max|dif|={dif:.4f}")

    canon_t5 = [canon(d) for d in t5["Departamento"]]
    # Corrida 12: el t5 vigente puede venir de GS_C (27 deptos) o de GS_C12 (26, sin Guaviare). En ambos
    # casos la corrección ya está aplicada y la Fase 1a no aplica.
    # Corrida 13: también GS_C13 (con CEA); el t5 de la corrida anterior puede venir de GS_C12.
    for hoja_corr in dict.fromkeys(["Proyeccion_Recaudo_GS_C", "Proyeccion_Recaudo_GS_C12", RECAUDO_2027_SHEET]):
        hc = cargar_recaudo_2027(hoja=hoja_corr)
        hc = pd.Series(hc["Recaudo_2027"].astype(float).values, index=[canon(d) for d in hc["Departamento"]])
        if (t5.set_index(pd.Index(canon_t5))["Recaudo_2027"] - hc.reindex(canon_t5)).abs().max() <= TOL_1:
            print("\n" + "=" * 100)
            print("FASE 1a NO APLICA SOBRE LA CORRIDA ACTUAL")
            print(f"  El t5 vigente ya se calculó con la hoja corregida '{hoja_corr}'. La corrección GS ya está")
            print("  aplicada (14-oct-2026) y su evidencia sigue en data/results/analisis_gs/.")
            print("=" * 100)
            raise SystemExit(2)
    check(len(t5) == 27, "Universo del modelo = 27 departamentos (t5 C7)", f"n={len(t5)}")
    check(len(set(canon_t5)) == 27, "Claves canonicas t5 unicas (sin doble conteo)")
    d_t5 = (t5.set_index(pd.Index(canon_t5))["Recaudo_2027"].sort_index()
            - recaudo_of.reindex(canon_t5).sort_index()).abs().max()
    if d_t5 > TOL_1:
        # ¿El t5 vigente ya viene de la hoja corregida (RECAUDO_2027_SHEET)?
        corr = cargar_recaudo_2027()
        corr = pd.Series(corr["Recaudo_2027"].astype(float).values,
                         index=[canon(d) for d in corr["Departamento"]])
        d_corr = (t5.set_index(pd.Index(canon_t5))["Recaudo_2027"].sort_index()
                  - corr.reindex(canon_t5).sort_index()).abs().max()
        if d_corr <= TOL_1:
            print("\n" + "=" * 100)
            print("FASE 1a NO APLICA SOBRE LA CORRIDA ACTUAL")
            print("  El t5 vigente (t5_asignacion_final_modelo.csv) ya se calculó con la hoja corregida "
                  f"'{RECAUDO_2027_SHEET}'.")
            print("  Fase 1a mide el impacto de la corrección GS partiendo del modelo SIN corregir, así que")
            print("  necesita un t5 calculado con 'Proyeccion_Recaudo'. La corrección ya está aplicada")
            print("  (14-oct-2026) y su evidencia sigue en data/results/analisis_gs/.")
            print("  Solo hace falta rehacer la cadena GS si cambia 'Proyección CFH 2027.xlsx'.")
            print("=" * 100)
            raise SystemExit(2)
    check(d_t5 <= TOL_1, "Recaudo oficial (decimales) == t5 C7 por depto (enteros)", f"max|dif|={d_t5:.4f}")

    san = recaudo_of.get("SAN ANDRES", 0.0)
    check(abs(recaudo_of.sum() - san - t5["Recaudo_2027"].sum()) <= 15.0,
          "Total oficial - San Andres == suma t5 (27 deptos)",
          f"oficial-sin-SAN={money(recaudo_of.sum() - san)} vs t5={money(t5['Recaudo_2027'].sum())}")
    print(f"    NOTA: el total oficial INCLUYE San Andres ({money(san)}), excluido del universo del modelo.")


def validar_gs(D, dom_dept, org_dept, org_by_rec_dept, dom_by_rec):
    """Valida la consistencia interna de las cifras de Grandes Superficies.

    Comprueba que el recaudo por domicilio se concentre en los 3 departamentos
    sede (Antioquia, Atlantico y Cundinamarca), que los totales de origen coincidan
    con los detalles por producto (tolerancia de hasta $2 millones por diferencias
    entre hojas) y que el mapeo por recaudador cierre contra el pivote del archivo.

    Args:
        D (dict): Diccionario con datos cargados de Grandes Superficies.
        dom_dept (dict[int, pd.Series]): Domicilio agregado por departamento para cada anio.
        org_dept (dict[int, pd.Series]): Origen atribuido por departamento para cada anio.
        org_by_rec_dept (dict[int, pd.Series]): Origen por par (recaudador, departamento).
        dom_by_rec (dict[int, pd.Series]): Domicilio total por recaudador para cada anio.

    Raises:
        AssertionError: Si alguna comprobacion de coherencia no se cumple.
    """
    print("\nVALIDACIONES GS 2027:")
    dom27 = dom_dept[2027]
    org27 = org_dept[2027]
    check(abs(dom27.sum() - GS_DOM_2027_TOTAL) <= TOL_1, "Suma GS domicilio 2027 (consolidada)",
          f"{money(dom27.sum())} vs {money(GS_DOM_2027_TOTAL)}")
    check(abs(org27.sum() - GS_ORIG_2027_TOTAL) <= TOL_2M, "Suma GS origen atribuido 2027 (matriz)",
          f"{money(org27.sum())} vs {money(GS_ORIG_2027_TOTAL)} (tol +/-2M)")
    det27 = D["sheet_rec_totals"]["PROYECCION ORIGEN GS 2027"]["total"]
    check(abs(det27 - org27.sum()) <= TOL_2M, "Matriz origen 2027 == detalle 2027 (nivel recaudador)",
          f"matriz={money(org27.sum())}, detalle={money(det27)}")
    for y in (2021, 2022, 2023, 2024, 2025):
        pat = f"RECAUDO ORIGEN GS {y}"
        det = D["sheet_rec_totals"][pat]["total"]
        check(abs(det - org_dept[y].sum()) <= TOL_2M, f"Matriz origen {y} == detalle {y}",
              f"matriz={money(org_dept[y].sum())}, detalle={money(det)}")
    piv = D["pivot"]["TOTAL"].reindex(RECAUDADORES).sum()
    check(abs(piv - org27.sum()) <= TOL_2M, f"Pivote {D['pivot']['hoja']} == matriz origen 2027",
          f"pivote={money(piv)}, matriz={money(org27.sum())}")

    # Concentracion de domicilio en los 3 departamentos sede
    sede = sorted(dom27[dom27 > 0].index)
    check(set(sede) == {"ANTIOQUIA", "ATLANTICO", "CUNDINAMARCA"},
          "Domicilio GS 2027 concentrado en 3 deptos-sede", str(sede))

    # Cobertura del mapeo frente al pivote por recaudador (FRUTA/HORTALIZA/OTRO)
    seg = D["seg2027"]
    for r in RECAUDADORES:
        f = seg.get((r, "FRUTAS"), 0.0)
        h = seg.get((r, "HORTALIZAS"), 0.0)
        o = seg.get((r, "NO_IDENTIFICADO"), 0.0)
        if D["pivot"]["FRUTA"] is not None:
            check(abs(f - D["pivot"]["FRUTA"].get(r, 0.0)) <= TOL_2M
                  and abs(h - D["pivot"]["HORTALIZA"].get(r, 0.0)) <= TOL_2M
                  and abs(o - D["pivot"]["OTRO"].get(r, 0.0)) <= TOL_2M,
                  f"Mapeo 2027 {r}: FRUTA/HORTALIZA/OTRO == pivote del archivo",
                  f"F={money(f)} H={money(h)} O={money(o)}")
        else:
            tot = D["pivot"]["TOTAL"].get(r, 0.0)
            check(abs((f + h + o) - tot) <= TOL_2M,
                  f"Mapeo 2027 {r}: FRUTA+HORTALIZA+OTRO == total del pivote {D['pivot']['hoja']}",
                  f"F={money(f)} H={money(h)} O={money(o)} pivote={money(tot)}")


# ── Construcción de tablas ───────────────────────────────────────────────────

def build_serie(D, dom_dept, org_dept, dom_rec, org_rec, disp):
    """Construye las series historicas 2021-2027 por departamento y recaudador.

    Diferencia los periodos de recaudo efectivo (2021-2025) de los proyectados
    (2026-2027) y calcula la brecha entre domicilio fiscal y origen atribuido.

    Args:
        D (dict): Diccionario de datos cargados.
        dom_dept (dict[int, pd.Series]): Serie de domicilio por departamento.
        org_dept (dict[int, pd.Series]): Serie de origen por departamento.
        dom_rec (dict[int, pd.Series]): Serie de domicilio por recaudador.
        org_rec (dict[int, pd.Series]): Serie de origen por recaudador.
        disp (dict[str, str]): Diccionario de nombres de presentacion departamental.

    Returns:
        tuple[pd.DataFrame, pd.DataFrame]: DataFrames con la serie departamental
            y la serie agrupada por recaudador.
    """
    filas = []
    activos = set()
    for y in YEARS:
        activos |= set(dom_dept[y][dom_dept[y] != 0].index)
        activos |= set(org_dept[y][org_dept[y] != 0].index)
    for y in YEARS:
        tipo = "EFECTIVO" if y <= 2025 else "PROYECCION"
        for d in sorted(activos):
            dom = float(dom_dept[y].get(d, 0.0))
            org = float(org_dept[y].get(d, 0.0))
            filas.append({"Anio": y, "Departamento": disp.get(d, d), "Tipo_Dato": tipo,
                          "GS_Domicilio": dom, "GS_Origen_Atribuido": org, "Gap": dom - org})
    serie = pd.DataFrame(filas)

    filas_r = []
    for y in YEARS:
        tipo = "EFECTIVO" if y <= 2025 else "PROYECCION"
        for r in RECAUDADORES:
            dom = float(dom_rec[y].get(r, 0.0))
            org = float(org_rec[y].get(r, 0.0))
            filas_r.append({"Anio": y, "Recaudador": r, "Tipo_Dato": tipo,
                            "GS_Domicilio": dom, "GS_Origen_Atribuido": org, "Gap": dom - org})
    serie_r = pd.DataFrame(filas_r)
    return serie, serie_r


def build_mapeo(D):
    """Elabora el inventario clasificado de productos de Grandes Superficies.

    Clasifica cada producto observado en los registros de origen entre 2021 y 2027,
    evalua la coincidencia con las palabras clave del modelo y calcula metricas
    de cobertura sobre el valor monetario total.

    Args:
        D (dict): Diccionario con los detalles de productos y catalogos cargados.

    Returns:
        tuple[pd.DataFrame, dict[str, float]]: DataFrame con la clasificacion
            producto a producto y diccionario de estadisticas de cobertura.

    Raises:
        AssertionError: Si se detectan columnas no identificadas con valores validos.
    """
    prod_vals = D["prod_vals"]
    raw_variants = D["raw_variants"]
    cat_map = D["cat_map"]
    keys = [k for k in prod_vals if k != "NAN"]
    nan_val = prod_vals.get("NAN", 0.0)
    if abs(nan_val) > 0:
        raise AssertionError(f"Columna sin encabezado con valor no nulo en los detalles: {nan_val}")

    def display_name(k):
        variantes = sorted(raw_variants.get(k, {k}))
        for v in variantes:
            if v == v.upper():
                return v
        return variantes[0]

    filas = []
    for k in sorted(keys):
        linea, nota = clasificar(k, cat_map)
        lk = linea_keyword(k)
        variantes = sorted(raw_variants.get(k, set()))
        if len(variantes) > 1:
            nota += " | variantes de escritura: " + ", ".join(variantes)
        filas.append({"producto": display_name(k), "linea": linea,
                      "valor_total": prod_vals[k],
                      "origen_keyword": bool(lk), "linea_keyword": lk or "", "nota": nota})
    mapeo = pd.DataFrame(filas)

    total = mapeo["valor_total"].sum()
    v_frutas = mapeo.loc[mapeo["linea"] == "FRUTAS", "valor_total"].sum()
    v_horta = mapeo.loc[mapeo["linea"] == "HORTALIZAS", "valor_total"].sum()
    v_no = mapeo.loc[mapeo["linea"] == "NO_IDENTIFICADO", "valor_total"].sum()
    no_ident = mapeo.loc[mapeo["producto"].str.upper().str.contains("NO IDENTIFICADO|NO SUJETOS"), "valor_total"].sum()
    kw_n = int(mapeo["origen_keyword"].sum())
    resid = v_no - no_ident
    stats = {"total": total, "frutas": v_frutas, "hortalizas": v_horta, "no": v_no,
             "no_ident_buckets": no_ident, "residual": resid,
             "pct_frutas": v_frutas / total * 100, "pct_horta": v_horta / total * 100,
             "pct_mapeado": (v_frutas + v_horta) / total * 100,
             "pct_no": v_no / total * 100, "pct_residual": resid / total * 100,
             "n_productos": len(mapeo), "n_keyword": kw_n,
             "n_trampas": int(((mapeo["linea_keyword"] != "") & (mapeo["linea_keyword"] != mapeo["linea"])).sum())}
    return mapeo, stats


def build_correccion(D, dom_dept, org_dept, org_by_rec_dept, dom_by_rec, disp, orden_t5):
    """Calcula las bases corregidas y los pisos legales bajo las Variantes A y B.

    Aplica el ajuste territorial de recaudo de Grandes Superficies para 2027:
    - Variante A: escala el origen de cada recaudador hasta cubrir su domicilio total.
    - Variante B: traslada solo el origen atribuido y prorratea el saldo en las sedes.
    Calcula el piso legal del 50% resultante y su variacion frente al esquema actual.
    Para detalles matematicos, ver docs/scripts/metodologia_variantes_a_b_gs.md.

    Args:
        D (dict): Diccionario con datos cargados.
        dom_dept (dict[int, pd.Series]): Domicilio 2027 por departamento.
        org_dept (dict[int, pd.Series]): Origen atribuido 2027 por departamento.
        org_by_rec_dept (dict[int, pd.Series]): Origen 2027 por recaudador y depto.
        dom_by_rec (dict[int, pd.Series]): Domicilio 2027 por recaudador.
        disp (dict[str, str]): Mapeo de nombres canonicos a nombres de presentacion.
        orden_t5 (list[str]): Lista ordenada de los 27 departamentos del modelo.

    Returns:
        tuple[pd.DataFrame, dict, float, pd.Series]: DataFrame departamental con
            bases y pisos corregidos, factores de escalamiento de la Variante A,
            ratio de atribucion de la Variante B y vector de remocion en sedes.
    """
    recaudo_of = D["recaudo_of"]
    dom27 = dom_dept[2027]
    org27 = org_dept[2027]

    # Variante A: escalar el vector de origen de cada recaudador hasta su propio domicilio
    factores = {}
    orig_A = pd.Series(0.0, index=org27.index)
    for r in RECAUDADORES:
        vec = org_by_rec_dept[2027].get(r, pd.Series(dtype=float))
        if vec.empty:
            vec = pd.Series(dtype=float)
        dom_r = float(dom_by_rec[2027].get(r, 0.0))
        suma_vec = float(vec.sum())
        if suma_vec == 0:
            factores[r] = None
            continue
        f = dom_r / suma_vec
        factores[r] = f
        for d, v in vec.items():
            orig_A[d] = orig_A.get(d, 0.0) + v * f

    # Variante B: mover solo lo atribuido; el gap queda en las sedes pro-rata al domicilio
    orig_B = org27.copy()
    ratio_B = float(orig_B.sum()) / float(dom27.sum())
    remocion_B = dom27 * ratio_B

    corr = pd.DataFrame(index=orden_t5 + ["SAN ANDRES"])
    corr["Departamento"] = [disp.get(k, k) for k in corr.index]
    corr["En_Universo_Modelo"] = [k != "SAN ANDRES" for k in corr.index]
    corr["Recaudo_2027_oficial"] = recaudo_of.reindex(corr.index).fillna(0.0)
    corr["GS_dom_2027"] = dom27.reindex(corr.index).fillna(0.0)
    corr["GS_orig_atribuido_2027"] = org27.reindex(corr.index).fillna(0.0)
    corr["GS_orig_variante_A"] = orig_A.reindex(corr.index).fillna(0.0)
    corr["GS_orig_variante_B"] = orig_B.reindex(corr.index).fillna(0.0)
    corr["Recaudo_corregido_A"] = corr["Recaudo_2027_oficial"] - corr["GS_dom_2027"] + corr["GS_orig_variante_A"]
    corr["Recaudo_corregido_B"] = (corr["Recaudo_2027_oficial"]
                                   - remocion_B.reindex(corr.index).fillna(0.0)
                                   + corr["GS_orig_variante_B"])
    corr["Piso_50_actual"] = corr["Recaudo_2027_oficial"] * PISO_FRACCION
    corr["Piso_50_A"] = corr["Recaudo_corregido_A"] * PISO_FRACCION
    corr["Piso_50_B"] = corr["Recaudo_corregido_B"] * PISO_FRACCION
    corr["delta_piso_A"] = corr["Piso_50_A"] - corr["Piso_50_actual"]
    corr["delta_piso_B"] = corr["Piso_50_B"] - corr["Piso_50_actual"]
    rec_pos = corr["Recaudo_2027_oficial"].where(corr["Recaudo_2027_oficial"] > 0)
    corr["pct_A"] = (corr["delta_piso_A"] / rec_pos * 100).fillna(0.0).round(4)
    corr["pct_B"] = (corr["delta_piso_B"] / rec_pos * 100).fillna(0.0).round(4)

    notas = {}
    notas["CUNDINAMARCA"] = "consolida BOGOTA D.C. (sede GS y origen atribuido a Bogota)"
    notas["ANTIOQUIA"] = "consolida SUB REGION URABA (origen)"
    notas["SAN ANDRES"] = "fuera del universo del modelo (EXCLUDED_ISLAS); incluido para cerrar el total oficial"
    for k in corr.index:
        if k not in notas and corr.loc[k, "Recaudo_2027_oficial"] == 0:
            notas[k] = "sin recaudo 2027 en la fuente"
    corr["Nota"] = [notas.get(k, "") for k in corr.index]

    return corr, factores, ratio_B, remocion_B


def build_impacto(D, corr, t5):
    """Simula la asignacion de recursos presupuestales bajo las bases corregidas.

    Replica la mecanica de distribucion (piso legal garantizado mas bolsa remanente
    de equidad distribuida segun el share del modelo) para estimar la variacion
    neta de recursos en cada uno de los 27 departamentos.

    Args:
        D (dict): Diccionario de fuentes cargadas.
        corr (pd.DataFrame): Tabla de correccion calculada por build_correccion.
        t5 (pd.DataFrame): Tabla de referencia con la asignacion oficial actual.

    Returns:
        tuple[pd.DataFrame, float]: DataFrame con las simulaciones de impacto
            departamental para las Variantes A y B, y monto total de la bolsa PNFH.

    Raises:
        AssertionError: Si la simulacion sin correccion no reproduce exactamente
            las asignaciones de referencia (margen maximo de $1 peso).
    """
    t5i = t5.set_index(pd.Index([canon(d) for d in t5["Departamento"]]))
    fijo = (t5i["Fito_Asignado"] + t5i["Proyectos_Asignado"] + t5i["Otros_Alianzas"]).astype(float)
    share = t5i["share_modelo"].astype(float)
    pnfh_piso_act = t5i["PNFH_Piso"].astype(float)
    pnfh_equ_act = (t5i["PNFH_Equidad"] + t5i["PNFH_Fomento"]).astype(float)
    pnfh_act = t5i["PNFH_Total"].astype(float)
    recibido_act = t5i["Total_Recibido"].astype(float)
    bolsa = float(t5["PNFH_Total"].sum())

    # Verificacion interna: la simulacion sin correccion debe replicar exactamente la Etapa 3 de t5
    faltante_test = (corr.loc[fijo.index, "Piso_50_actual"] - fijo).clip(lower=0)
    rem_test = bolsa - float(faltante_test.sum())
    d_piso_test = (faltante_test - pnfh_piso_act).abs().max()
    d_eq_test = (rem_test * share - pnfh_equ_act).abs().max()
    check(d_piso_test <= TOL_1, "Self-test Etapa 3: faltante simulado (sin correccion) == PNFH_Piso de t5",
          f"max|dif|={d_piso_test:.4f}")
    check(d_eq_test <= TOL_1, "Self-test Etapa 3: equidad simulada (sin correccion) == PNFH_Equidad de t5",
          f"max|dif|={d_eq_test:.4f}")
    check(abs(bolsa - PNFH_REMANENTE_2027) <= 0.01, "Bolsa PNFH (sum PNFH_Total de t5)",
          money(bolsa))

    filas = []
    for var, piso_col in (("A", "Piso_50_A"), ("B", "Piso_50_B")):
        piso_corr = corr.loc[fijo.index, piso_col]
        faltante_sim = (piso_corr - fijo).clip(lower=0)
        remanente_sim = bolsa - float(faltante_sim.sum())
        equidad_sim = remanente_sim * share
        pnfh_sim = faltante_sim + equidad_sim
        for d in fijo.index:
            filas.append({
                "Departamento": t5i.loc[d, "Departamento"], "Variante": var,
                "Delta_Base_2027": float(corr.loc[d, f"Recaudo_corregido_{var}"] - corr.loc[d, "Recaudo_2027_oficial"]),
                "Delta_Piso_50": float(corr.loc[d, f"delta_piso_{var}"]),
                "Piso_50_Corregido": float(piso_corr[d]),
                "Recibido_Fijo_Actual": float(fijo[d]),
                "Faltante_Actual": float(pnfh_piso_act[d]),
                "Faltante_Simulado": float(faltante_sim[d]),
                "Delta_Faltante": float(faltante_sim[d] - pnfh_piso_act[d]),
                "Remanente_PNFH_Simulado_aprox": remanente_sim,
                "Equidad_Actual": float(pnfh_equ_act[d]),
                "Equidad_Aproximada_aprox": float(equidad_sim[d]),
                "Delta_Equidad_aprox": float(equidad_sim[d] - pnfh_equ_act[d]),
                "PNFH_Actual": float(pnfh_act[d]),
                "PNFH_Simulado_aprox": float(pnfh_sim[d]),
                "Delta_PNFH_aprox": float(pnfh_sim[d] - pnfh_act[d]),
                "Total_Recibido_Actual": float(recibido_act[d]),
                "Total_Recibido_Aprox": float(recibido_act[d] + pnfh_sim[d] - pnfh_act[d]),
                "Delta_Total_Recibido_aprox": float(pnfh_sim[d] - pnfh_act[d]),
            })
    imp = pd.DataFrame(filas)
    return imp, bolsa


def validar_correccion(D, corr, imp):
    """Comprueba que las correcciones mantengan el balance presupuestal total.

    Valida que la suma nacional de recaudo y la suma de pisos del 50% sean identicas
    a los totales oficiales (diferencia menor a $1 peso por redondeo), y que el impacto
    neto en la bolsa sea estrictamente de suma cero.

    Args:
        D (dict): Diccionario de fuentes cargadas.
        corr (pd.DataFrame): Tabla de correccion de recaudo y pisos.
        imp (pd.DataFrame): Tabla de simulacion de impacto presupuestal.

    Raises:
        AssertionError: Si alguna de las condiciones de balance global no se cumple.
    """
    print("\nVALIDACIONES DE LAS VARIANTES:")
    check(abs(corr["Recaudo_corregido_A"].sum() - RECAUDO_2027_TOTAL) <= TOL_1,
          "Suma Recaudo_corregido_A == total oficial", money(corr['Recaudo_corregido_A'].sum()))
    check(abs(corr["Recaudo_corregido_B"].sum() - RECAUDO_2027_TOTAL) <= TOL_1,
          "Suma Recaudo_corregido_B == total oficial", money(corr['Recaudo_corregido_B'].sum()))
    check(abs(corr["Piso_50_A"].sum() - PISO_50_TOTAL) <= TOL_1, "Suma Piso_50_A",
          money(corr['Piso_50_A'].sum()))
    check(abs(corr["Piso_50_B"].sum() - PISO_50_TOTAL) <= TOL_1, "Suma Piso_50_B",
          money(corr['Piso_50_B'].sum()))
    check(abs(corr["GS_dom_2027"].sum() - GS_DOM_2027_TOTAL) <= TOL_1, "Suma GS_dom_2027 en la tabla",
          money(corr['GS_dom_2027'].sum()))
    check(abs(corr["GS_orig_atribuido_2027"].sum() - GS_ORIG_2027_TOTAL) <= TOL_2M,
          "Suma GS_orig_atribuido_2027 en la tabla", money(corr['GS_orig_atribuido_2027'].sum()))
    check(len(corr) == 28 and int(corr["En_Universo_Modelo"].sum()) == 27,
          "Tabla de correccion: 27 deptos del modelo + San Andres", f"n={len(corr)}")
    for var in ("A", "B"):
        d = imp[imp["Variante"] == var]["Delta_Total_Recibido_aprox"]
        check(abs(d.sum()) <= TOL_1, f"Impacto {var}: suma-por-depto de Delta_Total_Recibido_aprox == 0 (bolsa fija)",
              f"{money(d.sum())}")


# ── Resumen de consola ───────────────────────────────────────────────────────

def resumen(D, dom_dept, org_dept, dom_rec, org_rec, corr, factores, ratio_B,
            mapeo, stats, imp, notas_calidad):
    """Muestra en consola el informe consolidado con los resultados del analisis.

    Imprime las cifras historicas de Grandes Superficies, el factor de escalamiento
    de cada recaudador, las estadisticas de clasificacion de productos, los mayores
    incrementos y reducciones en piso legal por departamento y las notas de calidad.

    Args:
        D (dict): Diccionario de fuentes cargadas.
        dom_dept (dict): Serie de domicilio por departamento y anio.
        org_dept (dict): Serie de origen por departamento y anio.
        dom_rec (dict): Serie de domicilio por recaudador y anio.
        org_rec (dict): Serie de origen por recaudador y anio.
        corr (pd.DataFrame): Resultados de correccion de base y piso por departamento.
        factores (dict): Factores de escalamiento por recaudador para la Variante A.
        ratio_B (float): Proporcion de reasignacion de la Variante B.
        mapeo (pd.DataFrame): Tabla de clasificacion de productos.
        stats (dict): Estadisticas de clasificacion de productos.
        imp (pd.DataFrame): Resultados de simulacion de impacto presupuestal.
        notas_calidad (list[str]): Hallazgos sobre la calidad de datos de las fuentes.
    """
    print("\n" + "=" * 100)
    print("RESUMEN")
    print("=" * 100)

    print("\n[GS por anio] domicilio / origen atribuido / gap (COP):")
    for y in YEARS:
        dom = float(dom_rec[y].sum())
        org = float(org_rec[y].sum())
        print(f"  {y}: dom={money0(dom):>14s}  orig={money0(org):>14s}  gap={money0(dom - org):>14s}"
              f"  ({'efectivo' if y <= 2025 else 'PROYECCION'})")

    print("\n[GAP 2027 por recaudador] dom / orig / gap / factor variante A:")
    for r in RECAUDADORES:
        dom = float(dom_rec[2027].get(r, 0.0))
        org = float(org_rec[2027].get(r, 0.0))
        f = factores.get(r)
        fs = f"{f:.4f}" if f is not None else "n/a"
        marca = "  <-- escala hacia ABAJO (reporta mas origen que domicilio)" if f is not None and f < 1 else ""
        print(f"  {r:10s} dom={money(dom):>18s} orig={money(org):>18s} gap={money(dom - org):>18s}  factorA={fs}{marca}")

    print("\n[MAPEO PRODUCTOS] valor total 2021-2025+2027 (nivel recaudador):")
    print(f"  productos distintos: {stats['n_productos']} | coinciden con palabras clave del modelo: {stats['n_keyword']}"
          f" | trampas substring corregidas: {stats['n_trampas']}")
    print(f"  FRUTAS: {money(stats['frutas'])} ({stats['pct_frutas']:.2f}%)  "
          f"HORTALIZAS: {money(stats['hortalizas'])} ({stats['pct_horta']:.2f}%)")
    print(f"  mapeado a linea: {stats['pct_mapeado']:.2f}% del valor | "
          f"NO_IDENTIFICADO: {stats['pct_no']:.2f}%")
    print(f"  residual sin clasificar (excluyendo buckets NO IDENTIFICADO/NO SUJETOS): "
          f"{money(stats['residual'])} = {stats['pct_residual']:.2f}% del valor (meta < 2%)")

    for var in ("A", "B"):
        print(f"\n[VARIANTE {var}] delta_piso_50 por depto (universo 27):")
        sub = corr[corr["En_Universo_Modelo"]].copy()
        etiqueta = ("correccion completa pro-rata por recaudador" if var == "A"
                    else "conservadora: solo lo documentado; gap queda en las sedes")
        print(f"  ({etiqueta})")
        perdedores = sub[sub[f"delta_piso_{var}"] < 0].sort_values(f"delta_piso_{var}").head(5)
        print(f"  TOP {len(perdedores)} PERDEDORES:")
        for k, r in perdedores.iterrows():
            print(f"    {r['Departamento']:20s} delta_piso={money(r[f'delta_piso_{var}']):>20s}"
                  f"  ({r[f'pct_{var}']:+.2f}% del Recaudo_2027)")
        ganadores = sub[sub[f"delta_piso_{var}"] > 0].sort_values(f"delta_piso_{var}", ascending=False).head(10)
        print(f"  TOP {len(ganadores)} GANADORES:")
        for k, r in ganadores.iterrows():
            print(f"    {r['Departamento']:20s} delta_piso={money(r[f'delta_piso_{var}']):>20s}"
                  f"  ({r[f'pct_{var}']:+.2f}% del Recaudo_2027)")
        san = corr.loc["SAN ANDRES", f"delta_piso_{var}"]
        print(f"    (SAN ANDRES, fuera del universo: delta_piso={money(san)})")
        imp_v = imp[imp["Variante"] == var]
        mejor = imp_v.sort_values("Delta_Total_Recibido_aprox", ascending=False).head(3)
        peor = imp_v.sort_values("Delta_Total_Recibido_aprox").head(3)
        print("    Delta_Total_Recibido_aprox extremos: " +
              ", ".join(f"{r['Departamento']} {money0(r['Delta_Total_Recibido_aprox'])}" for _, r in mejor.iterrows()) +
              " | " +
              ", ".join(f"{r['Departamento']} {money0(r['Delta_Total_Recibido_aprox'])}" for _, r in peor.iterrows()))
        print(f"    sum faltante_simulado={money(imp_v['Faltante_Simulado'].sum())}  "
              f"remanente_simulado={money(imp_v['Remanente_PNFH_Simulado_aprox'].iloc[0])}")

    print("\n[NOTAS DE CALIDAD DE DATOS]")
    for n in notas_calidad:
        print(f"  - {n}")


# ── Main ─────────────────────────────────────────────────────────────────────

def main():
    """Ejecuta el flujo completo de analisis de Grandes Superficies para 2027.

    Carga los datos fuente, valida consistencia de matrices y totales oficiales,
    calcula las correcciones territoriales bajo las Variantes A y B, evalua el
    impacto distributivo, exporta los archivos CSV de resultados e imprime el
    informe consolidado en consola.
    """
    D = load_all()
    dom, org = D["dom"], D["org"]
    t5 = D["t5"]

    dom_dept = {y: dom.groupby("_depto")[c].sum() for y, c in D["dom_y"].items()}
    org_dept = {y: org.groupby("_depto")[c].sum() for y, c in D["org_y"].items()}
    dom_rec = {y: dom.groupby("_rec")[c].sum() for y, c in D["dom_y"].items()}
    org_rec = {y: org.groupby("_rec")[c].sum() for y, c in D["org_y"].items()}
    dom_by_rec_dept = {y: dom.groupby(["_rec", "_depto"])[c].sum() for y, c in D["dom_y"].items()}
    org_by_rec_dept = {y: org.groupby(["_rec", "_depto"])[c].sum() for y, c in D["org_y"].items()}

    validar_base(D)
    validar_gs(D, dom_dept, org_dept, org_by_rec_dept, dom_rec)

    disp = {canon(d): d for d in t5["Departamento"]}
    disp["SAN ANDRES"] = "SAN ANDRES"
    orden_t5 = [canon(d) for d in t5["Departamento"]]

    serie, serie_r = build_serie(D, dom_dept, org_dept, dom_rec, org_rec, disp)
    mapeo, stats = build_mapeo(D)
    corr, factores, ratio_B, remocion_B = build_correccion(D, dom_dept, org_dept,
                                                          org_by_rec_dept, dom_rec, disp, orden_t5)
    imp, bolsa = build_impacto(D, corr, t5)
    validar_correccion(D, corr, imp)

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    serie.to_csv(OUT_DIR / "gs_serie_anual.csv", index=False, encoding="utf-8-sig")
    serie_r.to_csv(OUT_DIR / "gs_serie_recaudador.csv", index=False, encoding="utf-8-sig")
    mapeo.to_csv(OUT_DIR / "gs_mapeo_productos.csv", index=False, encoding="utf-8-sig")
    corr.reset_index(drop=True).to_csv(OUT_DIR / "gs_correccion_2027.csv", index=False, encoding="utf-8-sig")
    imp.to_csv(OUT_DIR / "gs_impacto_2027.csv", index=False, encoding="utf-8-sig")
    print(f"\n[OK] CSVs escritos en {OUT_DIR}")

    # Notas de calidad de datos detectadas en el analisis
    negativos = []
    for nombre, df, yc in (("origen", org, D["org_y"]), ("domicilio", dom, D["dom_y"])):
        for y, c in yc.items():
            col = df[c]
            for i in df.index[col < 0]:
                negativos.append(f"{nombre}: {df.loc[i, '_rec']} x {df.loc[i, 'DEPARTAMENTO']} "
                                  f"{y} = {money(col[i])}")
    notas_calidad = [
        "Celdas negativas (reversales/ajustes) en las matrices GS: " + "; ".join(negativos),
        "Historico disperso: CORBETA y MAKRO sin origen 2021; OLIMPICA sin origen 2023-2024; "
        "MAKRO sin origen 2023-2025 (solo 0.93M en 2022). El domicilio si existe todos los anios.",
        "2026 y 2027 son PROYECCION en ambas matrices (no efectivo).",
        "'RAIZ CHINA1' (25.0M) es variante tipografica de RAIZ CHINA; 'Rambutan' aparece con "
        "mayuscula/miniscula entre hojas (se unifican al normalizar).",
        "LENTEJA tiene valor neto negativo (-2,260) en el detalle historico.",
        "'PROYECCION ORIGEN GS 2027' tiene 2 columnas sin encabezado (una con 2 celdas sueltas que suman "
        "~62.0B, fuera de la estructura producto/recaudador); se excluyen del mapeo.",
        "El origen atribuido incluye BOGOTA como 'origen' (2.84B en 2027: intermediacion de bodegas/"
        "corabastos), que el modelo consolida en CUNDINAMARCA, y SAN ANDRES (0.92M), fuera del universo.",
        "t5 C7 guarda Recaudo_2027 redondeado a enteros; la base oficial tiene decimales (dif <= $1 por depto).",
    ]
    resumen(D, dom_dept, org_dept, dom_rec, org_rec, corr, factores, ratio_B,
            mapeo, stats, imp, notas_calidad)
    print("\n" + "=" * 100)
    print("Archivos generados:")
    for f in sorted(OUT_DIR.glob("*.csv")):
        print(f"  {f}")
    print("=" * 100)


if __name__ == "__main__":
    try:
        main()
    except PermissionError as e:
        print(f"\nERROR: no se pudo leer un archivo (¿abierto en Excel?): {e}")
        print("Cierre el archivo e intente de nuevo.")
        sys.exit(1)
