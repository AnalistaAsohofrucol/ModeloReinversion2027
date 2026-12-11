# -*- coding: utf-8 -*-
"""
Fase 3a — Modelo de Reinversión Territorial ASOHOFRUCOL 2027.
Corrección de Grandes Superficies (GS) usando datos de abastecimiento SIPSA (Variante C).

Resumen:
--------
Este script revisa la 'Variante C' para corregir la plata que las cadenas de Grandes
Superficies declaran en sus sedes principales (Bogotá, Medellín, Barranquilla) en lugar
del departamento donde realmente se cosechan las frutas y hortalizas.

En la 'Variante B' previa, la plata con origen reportado en Bogotá ($1.455M COP) se le
sumó completa a Cundinamarca, dejándola por encima de Antioquia. La 'Variante C' saca
esa plata de Cundinamarca y la reparte entre los departamentos que realmente abastecen
a Bogotá según los datos de SIPSA (2024-2025). El total de plata del país ($62.078M COP)
no cambia (balance cero-suma).

Documentación de Referencia:
----------------------------
- Fórmulas matemáticas y detalles: docs/scripts/metodologia_variante_c_gs_sipsa.md
- Contexto del proyecto y decisiones de Junta: docs/entregable_2027.md (Sección 6.1)
- Explicación del modelo general: docs/documentacion_tecnica_modelo_reinversion.md

Insumos y Salidas:
------------------
- Insumos: Microdatos de SIPSA (DANE), proyecciones CFH 2027 (domicilio, origen y detalle
  por municipio) y la base oficial de recaudo (Data_Parametros_2027.xlsx).
- Salidas (en data/results/analisis_gs/):
  * gs_correccion_2027_GS_C.csv: Tabla de recaudo corregido y piso del 50%.
  * gs_sipsa_bogota_shares.csv: Porcentajes de abastecimiento de cada departamento a Bogotá.
  * gs_contraste_B_vs_C.csv: Comparativo de plata entre la Variante B y la Variante C.
"""

import sys
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple, Union

import pandas as pd

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

REPO_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(REPO_ROOT))

from src.config import DATA_PARAMETROS_2027_PATH, SIPSA_PATH  # noqa: E402
from src.parametros_2027 import cargar_recaudo_2027  # noqa: E402
from src.wrangling import clean_depto_name  # noqa: E402

# ── Cifras Oficiales y Márgenes de Redondeo ─────────────────────────────────
# Metas de recaudo proyectadas para 2027 (en pesos COP)
RECAUDO_2027_TOTAL: int = 62_078_637_796
PISO_50_TOTAL: int = 31_039_318_898
GS_DOM_2027_TOTAL: int = 9_365_938_979
GS_ORIG_2027_TOTAL: int = 6_472_459_651

# Márgenes permitidos por diferencias de redondeo (ver docs/scripts/metodologia_variante_c_gs_sipsa.md § 3)
TOL_1: float = 1.0            # Máximo $1 peso de diferencia en sumas de plata
TOL_2M: float = 2_000_000.0   # Máximo $2 millones entre matriz y detalle (diferencia que viene del Excel)
TOL_15: float = 15.0          # Máximo $15 pesos al comparar números enteros con decimales
TOL_CENT: float = 0.01        # Máximo 1 centavo entre dos formas de calcular lo mismo
TOL_SHARE: float = 1e-9       # Para asegurar que los porcentajes sumen exactamente 100% (o 1.0)
MATCH_EPS: float = 0.01       # Margen de 1 centavo para que los municipios sumen igual al departamento

PISO_FRACCION: float = 0.50   # Mínimo legal del 50% de reinversión (Ley 118 de 1994, Art. 8)

# Datos de la ventana SIPSA para el mercado de Bogotá
SIPSA_ANIOS: Tuple[int, int] = (2024, 2025)
GRUPO_H: str = "VERDURAS Y HORTALIZAS"
GRUPO_F_RAW: Tuple[str, str] = ("FRUTA", "PLATANO")
LABEL_F: str = "FRUTA + PLATANO"
LABEL_H: str = "VERDURAS Y HORTALIZAS"
LABEL_AGGR: str = "AGREGADO (F+H)"

DATA_DIR: Path = REPO_ROOT / "data"
OUT_DIR: Path = DATA_DIR / "results" / "analisis_gs"
T5_PATH: Path = DATA_DIR / "results" / "evidencia" / "t5_asignacion_final_modelo.csv"
CORR_FASE1A: Path = OUT_DIR / "gs_correccion_2027.csv"
SEG_FASE1A: Path = OUT_DIR / "gs_segmentacion_2027.csv"
MAPEO_FASE1A: Path = OUT_DIR / "gs_mapeo_productos.csv"
HOJA_RECAUDO_OFICIAL: str = "Proyeccion_Recaudo"

# Cadenas de retail analizadas
RECAUDADORES: List[str] = [
    "EXITO", "OLIMPICA", "JMARTINS", "D1",
    "CENCOSUD", "CORBETA", "PRICESMART", "MAKRO",
]
FULL_REC_NAMES: Set[str] = {
    "ALMACENES EXITO S.A.",
    "CENCOSUD COLOMBIA S.A.",
    "COLOMBIANA DE COMERCIO SA SIGLAS CORBETA SA Y/O ALKOSTO SA",
    "D1 S A S",
    "JERONIMO MARTINS COLOMBIA S.A.S.",
    "MAKRO SUPERMAYORISTA S A S",
    "PRICESMART COLOMBIA S.A.S.",
    "SUPERTIENDAS Y DROGUERIAS OLIMPICA S.A.",
}

# Reglas para unificar nombres de departamentos en el modelo
CONS_DEPTO: Dict[str, str] = {
    "BOGOTA": "CUNDINAMARCA",
    "URABA": "ANTIOQUIA",
    "GUAJIRA": "LA GUAJIRA",
}

# Departamentos presentes en las filas de detalle
DEPTO_LEVEL: Set[str] = {
    "AMAZONAS", "ANTIOQUIA", "ARAUCA", "ATLANTICO", "BOGOTA", "BOLIVAR", "BOYACA",
    "CALDAS", "CAQUETA", "CASANARE", "CAUCA", "CESAR", "CHOCO", "CORDOBA",
    "CUNDINAMARCA", "GUAINIA", "GUAVIARE", "HUILA", "LA GUAJIRA", "MAGDALENA",
    "META", "NARINO", "NORTE DE SANTANDER", "PUTUMAYO", "QUINDIO", "RISARALDA",
    "SAN ANDRES", "SANTANDER", "SUCRE", "TOLIMA", "VALLE DEL CAUCA", "VAUPES",
    "VICHADA",
    "URABA",    # En la fuente viene separado de Antioquia
    "GUAJIRA",  # Nombre corto de La Guajira en la fuente
}


# ── Funciones de Utilidad ───────────────────────────────────────────────────

def strip_accents(text: Any) -> str:
    """Quita tildes de un texto."""
    s = unicodedata.normalize("NFD", str(text))
    return "".join(c for c in s if not unicodedata.combining(c))


def norm(text: Any) -> str:
    """Pasa el texto a mayúsculas, sin tildes ni espacios en las esquinas."""
    return strip_accents(text).upper().strip()


def canon(raw: Any) -> str:
    """Pasa el nombre de un departamento al nombre oficial usado en el modelo (ej. BOGOTA -> CUNDINAMARCA, URABA -> ANTIOQUIA)."""
    t = strip_accents(clean_depto_name(raw))
    return CONS_DEPTO.get(t, t)


def rec_key(name: str) -> Optional[str]:
    """Identifica el nombre corto de la cadena de retail (ej. 'ALMACENES EXITO' -> 'EXITO')."""
    n = " ".join(norm(name).split())
    for k in ("EXITO", "OLIMPICA", "JERONIMO", "CENCOSUD", "CORBETA", "PRICESMART", "MAKRO", "D1"):
        if k in n:
            return {"JERONIMO": "JMARTINS"}.get(k, k)
    return None


def money(x: float) -> str:
    """Muestra plata en pesos con 2 decimales (#,##0.00)."""
    return f"{x:,.2f}"


def money0(x: float) -> str:
    """Muestra plata en pesos enteros (#,##0)."""
    return f"{x:,.0f}"


def ton1(x: float) -> str:
    """Muestra toneladas con 1 decimal (#,##0.0)."""
    return f"{x:,.1f}"


def check(cond: bool, label: str, detail: str = "") -> None:
    """Revisa una condición: muestra [PASS] si cumple o [FAIL] y frena el programa si falla."""
    status = "PASS" if cond else "FAIL"
    print(f"  [{status}] {label}" + (f"  ->  {detail}" if detail else ""))
    if not cond:
        raise AssertionError(f"VALIDACION FALLIDA: {label}  ->  {detail}")


def find_xlsx(folder: Union[str, Path], target_ascii: str) -> Path:
    """Busca un archivo Excel por nombre, sin importar tildes o mayúsculas."""
    for p in Path(folder).glob("*.xlsx"):
        if norm(p.name) == norm(target_ascii):
            return p
    raise FileNotFoundError(f"No se encontro {target_ascii} en {folder}")


def sheet_by_norm(xl: pd.ExcelFile, pattern_ascii: str) -> str:
    """Encuentra el nombre exacto de una hoja de Excel a partir de un texto de búsqueda."""
    hits = [s for s in xl.sheet_names if norm(s) == norm(pattern_ascii)]
    if len(hits) != 1:
        raise ValueError(f"Hoja {pattern_ascii!r}: {len(hits)} coincidencias en {xl.sheet_names}")
    return hits[0]


def depto_level_name(name: Any) -> Optional[str]:
    """Devuelve el nombre del departamento si la fila es nivel departamento, o None si es un municipio."""
    if not isinstance(name, str):
        return None
    t = strip_accents(clean_depto_name(name))
    return t if t in DEPTO_LEVEL else None


# ── Carga y Limpieza de Datos ────────────────────────────────────────────────

def matriz_gs_2027(xl: pd.ExcelFile, path: Union[str, Path], pattern_ascii: str) -> pd.DataFrame:
    """Lee y organiza una hoja de proyección de Grandes Superficies para el año 2027."""
    df = pd.read_excel(path, sheet_name=sheet_by_norm(xl, pattern_ascii))
    df.columns = [norm(c) for c in df.columns]
    if "DEPARTAMENTO" not in df.columns:
        raise ValueError(f"{pattern_ascii}: sin columna DEPARTAMENTO: {list(df.columns)}")
    rec_col = df.columns[0]
    hits = [c for c in df.columns if "2027" in c and c not in (rec_col, "DEPARTAMENTO", "PERIODO")]
    if len(hits) != 1:
        raise ValueError(f"{pattern_ascii}: {len(hits)} columnas 2027: {hits}")
    df[rec_col] = df[rec_col].ffill()
    df["DEPARTAMENTO"] = df["DEPARTAMENTO"].ffill()
    df["_rec"] = df[rec_col].map(rec_key)
    if df["_rec"].isna().any():
        raise ValueError(f"{pattern_ascii}: recaudador sin clave: "
                         f"{df.loc[df['_rec'].isna(), rec_col].unique()}")
    matched = {" ".join(norm(v).split()) for v in df[rec_col].unique()}
    desconocidos = matched - FULL_REC_NAMES
    if desconocidos:
        raise ValueError(f"{pattern_ascii}: posible colision de recaudador: {desconocidos}")
    df["_clean"] = df["DEPARTAMENTO"].map(lambda s: strip_accents(clean_depto_name(s)))
    df["_depto"] = df["_clean"].map(lambda t: CONS_DEPTO.get(t, t))
    df["_v"] = pd.to_numeric(df[hits[0]], errors="coerce").fillna(0.0)
    return df


def base_oficial_2027() -> pd.Series:
    """Carga la base oficial de recaudo 2027 por sede de pago (hoja 'Proyeccion_Recaudo')."""
    df = pd.read_excel(DATA_PARAMETROS_2027_PATH, sheet_name=HOJA_RECAUDO_OFICIAL)
    depto_col, valor_col = df.columns[0], df.columns[1]
    df = df[[depto_col, valor_col]].copy()
    df.columns = ["Departamento", "Valor"]
    df["Departamento"] = df["Departamento"].apply(clean_depto_name)
    df = df[df["Departamento"] != ""].copy()
    df["Valor"] = pd.to_numeric(df["Valor"], errors="coerce").fillna(0.0)
    df = df.groupby("Departamento", as_index=False)["Valor"].sum()

    for origen, destino in (("BOGOTA", "CUNDINAMARCA"), ("URABA", "ANTIOQUIA")):
        fila = df[df["Departamento"] == origen]
        if fila.empty:
            continue
        valor = float(fila["Valor"].iloc[0])
        df.loc[df["Departamento"] == destino, "Valor"] += valor
        df = df[df["Departamento"] != origen].copy()
    df["_canon"] = df["Departamento"].map(canon)
    return df.groupby("_canon")["Valor"].sum()


def reconstruir_base(xl: pd.ExcelFile, path: Union[str, Path]) -> Dict[str, Any]:
    """Reconstruye el recaudo base sumando departamentos y Urabá, ignorando filas de región para no contar doble."""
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


def parse_detalle_2027(xl: pd.ExcelFile, path: Union[str, Path]) -> Dict[str, Any]:
    """Lee el detalle por municipio y comprueba que la suma de municipios cuadre con el total del departamento."""
    raw = pd.read_excel(path, sheet_name=sheet_by_norm(xl, "PROYECCION ORIGEN GS 2027"), header=None)
    header = [norm(c) for c in raw.iloc[0, :].tolist()]
    body = raw.iloc[1:, :].reset_index(drop=True)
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

    c0 = body.iloc[:, 0].astype(str)
    rec_rows = [i for i in range(len(body)) if rec_key(c0.iloc[i]) is not None]
    matched = {" ".join(norm(v).split()) for v in c0.iloc[rec_rows]}
    desconocidos = matched - FULL_REC_NAMES
    if desconocidos:
        raise ValueError(f"Detalle 2027: posible colision de recaudador: {desconocidos}")
    if len(rec_rows) != len(RECAUDADORES) or {rec_key(c0.iloc[i]) for i in rec_rows} != set(RECAUDADORES):
        raise ValueError(f"Detalle 2027: se esperaban exactamente los 8 GS, hay {len(rec_rows)} filas recaudador")

    def fila_vec(i):
        return pd.to_numeric(body.iloc[i, val_cols], errors="coerce").fillna(0.0)

    resultados = []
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
                if float((run - vec).abs().max()) <= MATCH_EPS and siguiente is not None:
                    cerrado = True
                    break
                j += 1
            if not cerrado:
                raise ValueError(
                    f"Bloque {rec}, depto {dn} (fila {i + 1}): los municipios no cierran el "
                    f"subtotal (subtotal hoja = {money(float(vec[tg_col]))}, "
                    f"acumulado municipios = {money(float(run[tg_col]))})")
            resultados.append((rec, dn, vec, j - i))
            depto_sum = depto_sum.add(vec, fill_value=0.0)
            i = j + 1
            n_deptos += 1
        dif = float((depto_sum - rec_vec).abs().max())
        check(dif <= MATCH_EPS, f"Detalle 2027, bloque {rec}: suma de deptos == fila recaudador (anti doble-conteo)",
              f"n_deptos={n_deptos}, max|dif|={dif:.6f}")

    print(f"    {len(prod_pos)} productos, {len(resultados)} filas (superficie x depto), "
          f"columnas sin encabezado (excluidas): {unnamed}")
    return {"prod_pos": prod_pos, "tg_col": tg_col, "val_cols": val_cols,
            "jerarquia": resultados, "n_rec_rows": len(rec_rows)}


def load_all() -> Dict[str, Any]:
    """Carga todos los datos necesarios: SIPSA, proyecciones de Grandes Superficies y la lista de 27 departamentos."""
    print("=" * 100)
    print("FASE 3a — VARIANTE C: BOGOTA-ORIGEN GS 2027 REDISTRIBUIDO POR ABASTECIMIENTO SIPSA (MERCADO BOGOTA)")
    print("(analisis independiente; NO modifica el pipeline de produccion)")
    print("=" * 100)

    # 1. Cargar datos de abastecimiento de SIPSA
    print(f"[1] SIPSA: {SIPSA_PATH.name}")
    sipsa = pd.read_csv(SIPSA_PATH, encoding="utf-8-sig")
    esperadas = ["Grupo", "Departamento Origen", "Fuente", "Año", "Toneladas Abastecidas"]
    if list(sipsa.columns) != esperadas:
        raise ValueError(f"SIPSA: columnas inesperadas: {list(sipsa.columns)} (esperadas {esperadas})")
    anios_sipsa = sorted(int(a) for a in sipsa["Año"].dropna().unique())
    if not set(SIPSA_ANIOS) <= set(anios_sipsa):
        raise ValueError(f"SIPSA: faltan anios de la ventana {SIPSA_ANIOS}; anios={anios_sipsa}")
    print(f"    {len(sipsa)} filas, grupos={sorted(sipsa['Grupo'].map(norm).unique())}, "
          f"anios={anios_sipsa}")

    # 2. Cargar proyecciones de Grandes Superficies
    cfh_path = find_xlsx(DATA_DIR, "Proyeccion CFH 2027.xlsx")
    print(f"[2] Fuente GS: {cfh_path.name}")
    xl = pd.ExcelFile(cfh_path)
    cat = pd.read_excel(cfh_path, sheet_name=sheet_by_norm(xl, "Categorias_Frutas_Hortalizas"), header=0)
    cat_map = {norm(r.iloc[0]): strip_accents(str(r.iloc[1])).upper().strip() for _, r in cat.iterrows()}
    dom = matriz_gs_2027(xl, cfh_path, "PROYECCION DOMICILIO GS")
    org = matriz_gs_2027(xl, cfh_path, "PROYECCION ORIGEN GS")
    org_bog_matrix = float(org.loc[org["_clean"] == "BOGOTA", "_v"].sum())
    print(f"    matriz 'PROYECCION ORIGEN GS', fila BOGOTA 2027 = {money(org_bog_matrix)}")

    # 3. Cargar base oficial de recaudo por domicilio
    print(f"[3] Base oficial (Data_Parametros_2027.xlsx / {HOJA_RECAUDO_OFICIAL}, domicilio puro)...")
    oficial = base_oficial_2027()

    # 4. Cargar datos actuales de producción (Variante B)
    print("[4] cargar_recaudo_2027 (cascada, hoja corregida GS_B — variante B aplicada)...")
    # Fase 3a parte de la variante B. Desde el 14-oct-2026 la cascada lee GS_C,
    # por eso se fija la hoja GS_B de forma explícita.
    rec_prod = cargar_recaudo_2027(hoja="Proyeccion_Recaudo_GS_B")
    rec_c = cargar_recaudo_2027(hoja="Proyeccion_Recaudo_GS_C")
    cargar_c = pd.Series([float(x) for x in rec_c["Recaudo_2027"]],
                         index=[canon(d) for d in rec_c["Departamento"]]).groupby(level=0).sum()
    _t = pd.DataFrame({"k": [canon(d) for d in rec_prod["Departamento"]],
                       "v": [float(x) for x in rec_prod["Recaudo_2027"]]})
    cargar = _t.groupby("k")["v"].sum()

    # 5. Reconstruir base oficial para control
    print("[5] Reconstruccion de la base oficial desde 'Proyeccion Domicilio 2027'...")
    reconstruccion = reconstruir_base(xl, cfh_path)

    # 6. Cargar los 27 departamentos del modelo
    print(f"[6] Evidencia C7 ({T5_PATH.name})...")
    t5 = pd.read_csv(T5_PATH, encoding="utf-8-sig")
    faltan = [c for c in ("Departamento", "Recaudo_2027", "Piso_Legal_50", "Total_Recibido")
              if c not in t5.columns]
    if faltan:
        raise ValueError(f"t5 no contiene las columnas {faltan}")
    # Corrida 12: si el t5 vigente ya no tiene a los departamentos excluidos (Guaviare), la Fase 3a trabaja sobre
    # el universo original de 27 con el recaudo de la hoja GS_C; el paso GV los saca después (hoja GS_C12).
    from src.config import EXCLUDED_SIN_RECAUDO  # noqa: E402
    presentes = {canon(d) for d in t5["Departamento"]}
    excluidos = [d for d in EXCLUDED_SIN_RECAUDO if canon(d) not in presentes]
    if excluidos:
        t5 = pd.concat([t5, pd.DataFrame({"Departamento": excluidos})], ignore_index=True)
        t5["Recaudo_2027"] = [cargar_c.get(canon(d), 0.0) for d in t5["Departamento"]]
        t5[["Piso_Legal_50", "Total_Recibido"]] = t5[["Piso_Legal_50", "Total_Recibido"]].fillna(0.0)
        orden = {k: i for i, k in enumerate(canon(d) for d in rec_c["Departamento"])}
        t5 = t5.sort_values("Departamento", key=lambda s: s.map(lambda d: orden.get(canon(d), 999))).reset_index(drop=True)
        print(f"    t5 sin {', '.join(excluidos)} (fuera del modelo): se usa el universo de 27 con la hoja GS_C")

    # 7. Cargar clasificación de productos (frutas, hortalizas, otros)
    if not MAPEO_FASE1A.exists():
        raise FileNotFoundError(f"No existe {MAPEO_FASE1A} (artefacto Fase 1a requerido)")
    m = pd.read_csv(MAPEO_FASE1A, encoding="utf-8-sig")
    csv_map = {norm(r["producto"]): r["linea"] for _, r in m.iterrows()}
    print(f"[7] Mapeo Fase 1a: {MAPEO_FASE1A.name} ({len(csv_map)} productos)")

    seg_df = None
    if SEG_FASE1A.exists():
        seg_df = pd.read_csv(SEG_FASE1A, encoding="utf-8-sig")
        print(f"    cross-check disponible: {SEG_FASE1A.name} ({len(seg_df)} filas)")
    else:
        print("    cross-check gs_segmentacion_2027.csv no presente (se omite)")

    disp = {canon(d): d for d in t5["Departamento"]}
    disp["SAN ANDRES"] = "SAN ANDRES"
    orden_t5 = [canon(d) for d in t5["Departamento"]]

    return {
        "xl": xl, "cfh": cfh_path, "cat_map": cat_map,
        "dom": dom, "org": org, "org_bog_matrix": org_bog_matrix,
        "oficial": oficial, "cargar": cargar, "cargar_c": cargar_c, "reconstruccion": reconstruccion,
        "t5": t5, "sipsa": sipsa, "csv_map": csv_map, "mapeo_df": m, "seg_df": seg_df,
        "disp": disp, "orden_t5": orden_t5,
    }


# ── Cálculo de Variantes A y B ───────────────────────────────────────────────

def construir_base_B(D: Dict[str, Any]) -> Dict[str, Any]:
    """Calcula las Variantes A y B previas para usarlas como punto de comparación."""
    dom27 = D["dom"].groupby("_depto")["_v"].sum()
    org27 = D["org"].groupby("_depto")["_v"].sum()
    dom_by_rec = D["dom"].groupby("_rec")["_v"].sum()
    org_by_rec_dept = D["org"].groupby(["_rec", "_depto"])["_v"].sum()

    factores = {}
    orig_A = pd.Series(0.0, index=org27.index)
    for r in RECAUDADORES:
        vec = org_by_rec_dept.get(r, pd.Series(dtype=float))
        if vec.empty:
            vec = pd.Series(dtype=float)
        dom_r = float(dom_by_rec.get(r, 0.0))
        suma_vec = float(vec.sum())
        if suma_vec == 0:
            factores[r] = None
            continue
        f = dom_r / suma_vec
        factores[r] = f
        for d, v in vec.items():
            orig_A[d] = orig_A.get(d, 0.0) + v * f

    orig_B = org27.copy()
    ratio_B = float(orig_B.sum()) / float(dom27.sum())
    remocion_B = dom27 * ratio_B

    corr = pd.DataFrame(index=D["orden_t5"] + ["SAN ANDRES"])
    corr["Departamento"] = [D["disp"].get(k, k) for k in corr.index]
    corr["En_Universo_Modelo"] = [k != "SAN ANDRES" for k in corr.index]
    corr["Recaudo_2027_oficial"] = D["oficial"].reindex(corr.index).fillna(0.0)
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

    return {"corr": corr, "factores": factores, "ratio_B": ratio_B,
            "remocion_B": remocion_B, "dom27": dom27, "org27": org27}


# ── Validaciones de la Base Oficial ──────────────────────────────────────────

def validar_base(D: Dict[str, Any]) -> None:
    """Revisa que el recaudo total sume los $62.078M y que coincida con los 27 departamentos del modelo."""
    print("\nVALIDACIONES DE BASE (fail-closed):")
    oficial = D["oficial"]
    recon = D["reconstruccion"]
    t5 = D["t5"]

    check(abs(oficial.sum() - RECAUDO_2027_TOTAL) <= TOL_1,
          "Base oficial (hoja Proyeccion_Recaudo, domicilio puro) cierra el total",
          f"suma={money(oficial.sum())} vs {money(RECAUDO_2027_TOTAL)}")
    check(abs(recon["serie"].sum() - RECAUDO_2027_TOTAL) <= TOL_1,
          "Base oficial reconstruida desde 'DEPARTAMENTO -' (+ 'SUB REGION - URABA') del CFH",
          f"suma={money(recon['serie'].sum())} vs {money(RECAUDO_2027_TOTAL)}")
    check(recon["n_region_rows"] == 0, "Sin filas REGION (sin doble conteo region->depto)",
          f"filas REGION={recon['n_region_rows']}, DEPARTAMENTO={recon['n_depto_rows']}, "
          f"SUB REGION={recon['n_sub_rows']}")
    check(abs(recon["total_fila"] - RECAUDO_2027_TOTAL) <= TOL_1,
          "Fila 'TOTAL RECAUDO REGIONALIZADO' de la fuente coincide", money(recon["total_fila"]))
    keys_recon = set(recon["serie"].index)
    keys_of = set(oficial.index)
    check(keys_recon == keys_of, "Mismas claves depto en reconstruccion y base oficial",
          f"solo_recon={sorted(keys_recon - keys_of)}, solo_oficial={sorted(keys_of - keys_recon)}")
    dif = (recon["serie"].reindex(keys_of).sort_index() - oficial.sort_index()).abs().max()
    check(dif <= TOL_1, "Reconstruccion == base oficial depto a depto", f"max|dif|={dif:.4f}")

    check(abs(D["cargar"].sum() - RECAUDO_2027_TOTAL) <= TOL_1,
          "cargar_recaudo_2027 (cascada, hoja GS_B) cierra el total",
          f"suma={money(D['cargar'].sum())} vs {money(RECAUDO_2027_TOTAL)}")

    check(len(t5) == 27, "Universo del modelo = 27 departamentos (t5 C7)", f"n={len(t5)}")
    canon_t5 = [canon(d) for d in t5["Departamento"]]
    check(len(set(canon_t5)) == 27, "Claves canonicas t5 unicas (sin doble conteo)")
    rec_t5 = t5.set_index(pd.Index(canon_t5))["Recaudo_2027"].sort_index()
    d_t5 = (rec_t5 - D["cargar"].reindex(canon_t5).sort_index()).abs().max()
    d_t5_c = (rec_t5 - D["cargar_c"].reindex(canon_t5).sort_index()).abs().max()
    if d_t5 <= TOL_1:
        check(True, "Recaudo t5 C7 == hoja GS_B por depto", f"max|dif|={d_t5:.4f}")
    else:
        # Corrida posterior al 14-oct-2026: el t5 vigente ya usa la variante C.
        check(d_t5_c <= TOL_1, "Recaudo t5 C7 == hoja GS_C por depto (variante C ya aplicada)",
              f"max|dif| vs GS_C={d_t5_c:.4f}; vs GS_B={d_t5:.4f}")

    san = float(D["cargar"].get("SAN ANDRES", 0.0))
    check(abs(D["cargar"].sum() - san - t5["Recaudo_2027"].sum()) <= TOL_15,
          "Base cascada - San Andres == suma t5 (27 deptos)",
          f"cascada-sin-SAN={money(D['cargar'].sum() - san)} vs t5={money(t5['Recaudo_2027'].sum())}")
    print(f"    NOTA: el total oficial INCLUYE San Andres ({money(san)} en la hoja GS_B), "
          f"excluido del universo del modelo (fila En_Universo_Modelo=False).")


def validar_gs_y_paridad(D: Dict[str, Any], B: Dict[str, Any]) -> None:
    """Revisa que el recaudo de Grandes Superficies cuadre con los totales esperados ($9.365M y $6.472M)."""
    print("\nVALIDACIONES GS 2027 + PARIDAD VARIANTE B (fail-closed):")
    corr = B["corr"]
    dom27, org27 = B["dom27"], B["org27"]

    check(abs(dom27.sum() - GS_DOM_2027_TOTAL) <= TOL_1, "Suma GS domicilio 2027 (consolidada)",
          f"{money(dom27.sum())} vs {money(GS_DOM_2027_TOTAL)}")
    check(abs(org27.sum() - GS_ORIG_2027_TOTAL) <= TOL_2M, "Suma GS origen atribuido 2027 (matriz)",
          f"{money(org27.sum())} vs {money(GS_ORIG_2027_TOTAL)} (tol +/-2M)")
    sede = sorted(dom27[dom27 > 0].index)
    check(set(sede) == {"ANTIOQUIA", "ATLANTICO", "CUNDINAMARCA"},
          "Domicilio GS 2027 concentrado en 3 deptos-sede", str(sede))

    check(abs(corr["Recaudo_corregido_A"].sum() - RECAUDO_2027_TOTAL) <= TOL_1,
          "Suma Recaudo_corregido_A == total oficial", money(corr["Recaudo_corregido_A"].sum()))
    check(abs(corr["Recaudo_corregido_B"].sum() - RECAUDO_2027_TOTAL) <= TOL_1,
          "Suma Recaudo_corregido_B == total oficial", money(corr["Recaudo_corregido_B"].sum()))
    check(abs(corr["Piso_50_A"].sum() - PISO_50_TOTAL) <= TOL_1, "Suma Piso_50_A",
          money(corr["Piso_50_A"].sum()))
    check(abs(corr["Piso_50_B"].sum() - PISO_50_TOTAL) <= TOL_1, "Suma Piso_50_B",
          money(corr["Piso_50_B"].sum()))
    check(len(corr) == 28 and int(corr["En_Universo_Modelo"].sum()) == 27,
          "Tabla de correccion: 27 deptos del modelo + San Andres", f"n={len(corr)}")

    dif_cas = (corr["Recaudo_corregido_B"].sort_index() - D["cargar"].reindex(corr.index).sort_index()).abs().max()
    check(dif_cas <= TOL_1, "Recaudo_corregido_B (recomputado) == cargar_recaudo_2027 por depto",
          f"max|dif|={dif_cas:.4f}")

    if not CORR_FASE1A.exists():
        print("    NOTA: gs_correccion_2027.csv no presente; paridad Fase 1a omitida.")
        return
    art = pd.read_csv(CORR_FASE1A, encoding="utf-8-sig")
    art_idx = [canon(d) for d in art["Departamento"]]
    check(art_idx == list(corr.index),
          "Paridad Fase 1a: mismo orden de departamentos que gs_correccion_2027.csv")
    art_i = art.set_index(pd.Index(art_idx))
    cols_num = ["Recaudo_2027_oficial", "GS_dom_2027", "GS_orig_atribuido_2027",
                "GS_orig_variante_A", "GS_orig_variante_B",
                "Recaudo_corregido_A", "Recaudo_corregido_B",
                "Piso_50_actual", "Piso_50_A", "Piso_50_B",
                "delta_piso_A", "delta_piso_B", "pct_A", "pct_B"]
    for c in cols_num:
        dif_c = (art_i[c].astype(float).sort_index() - corr[c].sort_index()).abs().max()
        check(dif_c <= TOL_1, f"Paridad Fase 1a: {c} == gs_correccion_2027.csv",
              f"max|dif|={dif_c:.6f}")
    check(list(art_i["En_Universo_Modelo"].astype(bool)) == list(corr["En_Universo_Modelo"]),
          "Paridad Fase 1a: En_Universo_Modelo identica")
    nota_art = art_i["Nota"].fillna("").astype(str)
    dif_nota = [(k, nota_art.loc[k], corr.loc[k, "Nota"])
                for k in corr.index if nota_art.loc[k] != str(corr.loc[k, "Nota"])]
    check(not dif_nota, "Paridad Fase 1a: columna Nota identica", str(dif_nota[:3]))


# ── Extracción de la Plata de Bogotá ─────────────────────────────────────────

def extraer_bogota(D: Dict[str, Any]) -> Dict[str, Any]:
    """Separa la plata asignada a Bogotá ($1.455M COP) en tres grupos: frutas, hortalizas y otros."""
    print("[8] Detalle 'PROYECCION ORIGEN GS 2027': extraccion del slice Bogota-origen...")
    det = parse_detalle_2027(D["xl"], D["cfh"])
    csv_map, cat_map = D["csv_map"], D["cat_map"]

    prod_class = {}
    for p in det["prod_pos"]:
        if p not in csv_map:
            raise KeyError(f"Producto {p!r} (hoja 2027) no esta en gs_mapeo_productos.csv "
                           f"(mapeo Fase 1a requerido)")
        linea = csv_map[p]
        if linea not in ("FRUTAS", "HORTALIZAS", "NO_IDENTIFICADO"):
            raise ValueError(f"linea inesperada para {p!r}: {linea!r}")
        if p in cat_map:
            linea_cat = {"FRUTA": "FRUTAS", "HORTALIZA": "HORTALIZAS",
                         "OTRO": "NO_IDENTIFICADO"}[cat_map[p]]
            if linea != linea_cat:
                raise ValueError(f"{p!r}: mapeo Fase 1a ({linea}) != hoja "
                                 f"Categorias ({linea_cat})")
        prod_class[p] = linea

    bog_rec, bog_prod, canon_tot = {}, {}, {}
    f_tot = h_tot = o_tot = 0.0
    for rec, dn, vec, _n in det["jerarquia"]:
        c = CONS_DEPTO.get(dn, dn)
        canon_tot[c] = canon_tot.get(c, 0.0) + float(vec[det["tg_col"]])
        if dn != "BOGOTA":
            continue
        f = h = o = 0.0
        for prod, posiciones in det["prod_pos"].items():
            v = sum(float(vec[p]) for p in posiciones)
            if v == 0:
                continue
            bog_prod[prod] = bog_prod.get(prod, 0.0) + v
            lc = prod_class[prod]
            if lc == "FRUTAS":
                f += v
            elif lc == "HORTALIZAS":
                h += v
            else:
                o += v
        tg = float(vec[det["tg_col"]])
        if abs(f + h + o - tg) > TOL_1:
            raise ValueError(f"BOGOTA {rec}: F+H+Otros != Total_General "
                             f"({money(f + h + o)} vs {money(tg)})")
        bog_rec[rec] = {"Frutas": f, "Hortalizas": h, "Otros": o, "TG": tg}
        f_tot += f
        h_tot += h
        o_tot += o

    canon_tot = pd.Series(canon_tot)
    print(f"    filas BOGOTA: {len(bog_rec)} de 8 recaudadores; "
          f"BogF={money(f_tot)} BogH={money(h_tot)} BogOtros={money(o_tot)}")
    return {"det": det, "prod_class": prod_class, "bog_rec": bog_rec, "bog_prod": bog_prod,
            "F": f_tot, "H": h_tot, "Otros": o_tot, "canon_tot": canon_tot}


def validar_bogota(D: Dict[str, Any], B: Dict[str, Any], bog: Dict[str, Any]) -> None:
    """Verifica que la plata extraída de Bogotá coincida con la matriz y con lo que tenía Cundinamarca."""
    print("\nVALIDACIONES DE LA EXTRACCION BOGOTA-ORIGEN 2027 (fail-closed):")
    corr = B["corr"]
    org27 = B["org27"]
    bog_total = bog["F"] + bog["H"] + bog["Otros"]

    check(abs(bog_total - D["org_bog_matrix"]) <= TOL_1,
          "Detalle Bogota-origen (F+H+Otros) == fila BOGOTA 2027 de la matriz",
          f"detalle={money(bog_total)} vs matriz={money(D['org_bog_matrix'])}")

    cun_bog = bog["canon_tot"].get("CUNDINAMARCA", 0.0)
    check(abs(org27.get("CUNDINAMARCA", 0.0) - cun_bog) <= TOL_2M,
          "Matriz origen 2027 CUNDINAMARCA (canon) == suma del detalle (canon)",
          f"matriz={money(org27.get('CUNDINAMARCA', 0.0))} vs detalle={money(cun_bog)}")
    cun_propio = cun_bog - bog_total
    print(f"    DONDE ESTA: GS_orig_variante_B[CUNDINAMARCA] = {money(cun_bog)} "
          f"= Bogota-origen {money(bog_total)} + Cundinamarca propio {money(cun_propio)}")
    check(abs(corr.loc["CUNDINAMARCA", "GS_orig_variante_B"] - cun_bog) <= TOL_2M,
          "GS_orig_variante_B[CUNDINAMARCA] (tabla) contiene el Bogota-origen + CUN propio",
          f"tabla={money(corr.loc['CUNDINAMARCA', 'GS_orig_variante_B'])}")
    check(corr.loc["CUNDINAMARCA", "GS_orig_variante_B"] >= bog_total,
          "El Bogota-origen cabe dentro de GS_orig_variante_B[CUNDINAMARCA]",
          f"GS_orig_B[CUN]={money(corr.loc['CUNDINAMARCA', 'GS_orig_variante_B'])} "
          f">= Bogota-origen={money(bog_total)}")

    tot_det = float(bog["canon_tot"].sum())
    check(abs(tot_det - org27.sum()) <= TOL_2M,
          "Suma del detalle (canon) == suma matriz origen 2027",
          f"detalle={money(tot_det)} vs matriz={money(org27.sum())}")
    per_canon = (bog["canon_tot"].reindex(org27.index.union(bog["canon_tot"].index)).fillna(0.0)
                 .sort_index() - org27.reindex(
                     org27.index.union(bog["canon_tot"].index)).fillna(0.0).sort_index()).abs().max()
    check(per_canon <= TOL_2M, "Detalle (canon) == matriz origen 2027 depto a depto",
          f"max|dif|={per_canon:.4f}")

    if D["seg_df"] is not None:
        seg = D["seg_df"]
        seg_bog = seg[seg["Departamento"].astype(str).map(norm) == "BOGOTA"]
        fallos = []
        for r in RECAUDADORES:
            sub = seg_bog[seg_bog["Superficie"] == r]
            mio = bog["bog_rec"].get(r)
            if mio is None and sub.empty:
                continue
            if mio is None or sub.empty:
                fallos.append((r, "solo en una fuente"))
                continue
            for col, k in (("Frutas", "F"), ("Hortalizas", "H"),
                           ("Otros", "O"), ("Total_General", "TG")):
                if abs(float(sub.iloc[0][col]) - mio[{"F": "Frutas", "H": "Hortalizas",
                                                     "O": "Otros", "TG": "TG"}[k]]) > TOL_1:
                    fallos.append((r, col))
        check(not fallos,
              "Slice Bogota por superficie == gs_segmentacion_2027.csv (Fase previa)",
              f"{len(seg_bog)} filas BOGOTA en el CSV; diferencias: {fallos}")
        check(abs(float(seg_bog["Total_General"].sum()) - bog_total) <= TOL_1,
              "Total Bogota-origen == suma filas BOGOTA de gs_segmentacion_2027.csv",
              f"csv={money(float(seg_bog['Total_General'].sum()))} vs parseo={money(bog_total)}")
    else:
        print("    NOTA: cross-check gs_segmentacion_2027.csv omitido (no presente).")

    pct_otros = bog["Otros"] / bog_total * 100 if bog_total else 0.0
    mdf = D["mapeo_df"]
    tot_map = float(mdf["valor_total"].sum())
    no_map = float(mdf.loc[mdf["linea"] == "NO_IDENTIFICADO", "valor_total"].sum())
    buckets = float(mdf.loc[mdf["producto"].astype(str).str.upper()
                            .str.contains("NO IDENTIFICADO|NO SUJETOS"), "valor_total"].sum())
    print(f"    REPORTE: BogOtros = {money(bog['Otros'])} = {pct_otros:.2f}% del Bogota-origen; "
          f"global Fase 1a: linea NO_IDENTIFICADO {no_map / tot_map * 100:.2f}% "
          f"(de la cual residual sin clasificar {(no_map - buckets) / tot_map * 100:.2f}%) "
          f"— magnitudes consistentes.")


# ── Cálculo de Porcentajes de Abastecimiento SIPSA ───────────────────────────

def construir_shares(D: Dict[str, Any]) -> Dict[str, Any]:
    """Calcula el porcentaje de comida que cada departamento le vende a Bogotá (SIPSA 2024-2025)."""
    print("[9] SIPSA: mercado de Bogota, ventana "
          + " + ".join(str(a) for a in SIPSA_ANIOS) + " (promedio de anios completos)...")
    df = D["sipsa"].copy()
    df["_g"] = df["Grupo"].map(norm)
    df["_fn"] = df["Fuente"].map(norm)
    df["_clean"] = df["Departamento Origen"].map(lambda s: strip_accents(clean_depto_name(s)))
    df["_canon"] = df["_clean"].map(lambda t: CONS_DEPTO.get(t, t))

    mkt = df[df["_fn"].str.contains("BOGOTA")].copy()
    fuentes = sorted(mkt["Fuente"].unique())
    if not fuentes:
        raise ValueError("SIPSA: sin fuentes del mercado de Bogota (Fuente contiene BOGOTA)")
    ton_fuente = {}
    for f in fuentes:
        sub = mkt[mkt["Fuente"] == f]
        ton_fuente[f] = {a: float(sub.loc[sub["Año"] == a, "Toneladas Abastecidas"].sum())
                         for a in SIPSA_ANIOS}
        for a in SIPSA_ANIOS:
            if int((sub["Año"] == a).sum()) == 0:
                raise ValueError(f"SIPSA: fuente {f!r} sin filas en {a} (ventana incompleta)")

    # 2026 viene incompleto (~50%), por eso se excluye del promedio
    ev = mkt[mkt["Año"].isin((2025, 2026))].groupby(["_g", "Año"])["Toneladas Abastecidas"].sum()
    ev26 = {g: float(ev.get((g, 2026), 0.0)) for g in sorted(mkt["_g"].unique())}
    ev25 = {g: float(ev.get((g, 2025), 0.0)) for g in sorted(mkt["_g"].unique())}

    w = mkt[mkt["Año"].isin(SIPSA_ANIOS)].copy()
    universo = D["orden_t5"]
    es_bog = w["_clean"] == "BOGOTA"
    es_na = w["_clean"] == "N.A."
    es_fuera = (~w["_canon"].isin(universo)) & ~es_bog & ~es_na
    exclusiones = {
        "BOGOTA (intermediacion, no vuelve como origen)": (es_bog, w[es_bog]),
        "n.a. (origen no definido)": (es_na, w[es_na]),
        "fuera del universo del modelo": (es_fuera, w[es_fuera]),
    }
    keep = w[~(es_bog | es_na | es_fuera)].copy()
    platano = float(keep.loc[keep["_g"] == "PLATANO", "Toneladas Abastecidas"].sum())
    if set(keep["_canon"]) - set(universo):
        raise ValueError(f"SIPSA: origenes fuera del universo tras exclusion: "
                         f"{sorted(set(keep['_canon']) - set(universo))}")

    def ton_anio(grupos, anio):
        sub = keep[(keep["_g"].isin(grupos)) & (keep["Año"] == anio)]
        return sub.groupby("_canon")["Toneladas Abastecidas"].sum().reindex(universo).fillna(0.0)

    slices = {}
    for etiqueta, grupos in ((LABEL_H, (GRUPO_H,)), (LABEL_F, GRUPO_F_RAW),
                             (LABEL_AGGR, GRUPO_F_RAW + (GRUPO_H,))):
        t24, t25 = ton_anio(grupos, SIPSA_ANIOS[0]), ton_anio(grupos, SIPSA_ANIOS[1])
        prom = (t24 + t25) / 2.0
        if float(prom.sum()) <= 0:
            raise ValueError(f"SIPSA: slice {etiqueta!r} sin tonelaje en la ventana")
        slices[etiqueta] = {"ton_2024": t24, "ton_2025": t25, "ton_prom": prom,
                            "share": prom / prom.sum()}

    return {"fuentes": fuentes, "ton_fuente": ton_fuente, "ev25": ev25, "ev26": ev26,
            "exclusiones": exclusiones, "keep": keep, "slices": slices,
            "ton_platano": platano, "n_mkt": len(mkt)}


def validar_shares(D: Dict[str, Any], S: Dict[str, Any]) -> None:
    """Revisa que los porcentajes de SIPSA sumen exactamente 100% y estén los 27 departamentos."""
    print("\nVALIDACIONES SHARES SIPSA (fail-closed):")
    for etiqueta, sl in S["slices"].items():
        s = float(sl["share"].sum())
        check(abs(s - 1.0) <= TOL_SHARE, f"Slice {etiqueta}: shares suman 1", f"suma={s:.12f}")
        check(set(sl["share"].index) == set(D["orden_t5"]),
              f"Slice {etiqueta}: universo completo (27 deptos del modelo)")
    print("    Tonelaje por slice (2024, 2025, promedio):")
    for etiqueta, sl in S["slices"].items():
        print(f"      {etiqueta:22s} ton_2024={ton1(sl['ton_2024'].sum()):>12s} "
              f"ton_2025={ton1(sl['ton_2025'].sum()):>12s} "
              f"ton_prom={ton1(sl['ton_prom'].sum()):>12s}")
    print(f"      (el grupo SIPSA PLATANO, {ton1(S['ton_platano'])} t en la ventana, "
          f"va dentro del slice {LABEL_F}: el modelo consolida PLATANO en frutas)")
    for nombre, (_mask, sub) in S["exclusiones"].items():
        if len(sub):
            print(f"    EXCLUIDO y renormalizado — {nombre}: "
                  f"{ton1(float(sub['Toneladas Abastecidas'].sum()))} t "
                  f"({len(sub)} filas; origenes={sorted(sub['_clean'].unique())})")
        else:
            print(f"    EXCLUIDO y renormalizado — {nombre}: sin filas en la ventana")


# ── Cálculo de la Variante C ─────────────────────────────────────────────────

def construir_variante_c(D: Dict[str, Any], B: Dict[str, Any],
                         bog: Dict[str, Any], S: Dict[str, Any]) -> Dict[str, Any]:
    """Aplica la Variante C: le resta a Cundinamarca la plata de Bogotá y la reparte según los porcentajes de SIPSA."""
    corr = B["corr"].copy()
    bog_f, bog_h, bog_o = bog["F"], bog["H"], bog["Otros"]
    bog_total = bog_f + bog_h + bog_o

    sh_f = S["slices"][LABEL_F]["share"].reindex(corr.index).fillna(0.0)
    sh_h = S["slices"][LABEL_H]["share"].reindex(corr.index).fillna(0.0)
    sh_o = S["slices"][LABEL_AGGR]["share"].reindex(corr.index).fillna(0.0)
    dist_f, dist_h, dist_o = sh_f * bog_f, sh_h * bog_h, sh_o * bog_o
    dist = dist_f + dist_h + dist_o

    # Cundinamarca entrega el 100% de Bogotá y recibe solo su parte real como proveedor
    retira = pd.Series(0.0, index=corr.index)
    retira["CUNDINAMARCA"] = bog_total

    corr["GS_orig_variante_C"] = corr["GS_orig_variante_B"] - retira + dist
    corr["Recaudo_corregido_C"] = corr["Recaudo_corregido_B"] - retira + dist
    corr["Piso_50_C"] = corr["Recaudo_corregido_C"] * PISO_FRACCION
    corr["delta_piso_C"] = corr["Piso_50_C"] - corr["Piso_50_B"]
    rec_pos = corr["Recaudo_2027_oficial"].where(corr["Recaudo_2027_oficial"] > 0)
    corr["pct_C"] = (corr["delta_piso_C"] / rec_pos * 100).fillna(0.0).round(4)

    notas = {k: str(corr.loc[k, "Nota"]) for k in corr.index}
    notas["CUNDINAMARCA"] = ("consolida BOGOTA D.C. (sede GS); variante C: Bogota-origen "
                             "redistribuido por abastecimiento SIPSA del mercado de Bogota "
                             f"({SIPSA_ANIOS[0]}-{SIPSA_ANIOS[1]})")
    for k in corr.index:
        if k != "CUNDINAMARCA" and float(dist[k]) > 0:
            notas[k] = (notas[k] + "; " if notas[k] else "") + \
                "variante C: recibe share SIPSA del Bogota-origen"
    corr["Nota"] = [notas.get(k, "") for k in corr.index]

    return {"corr": corr, "dist": dist, "dist_f": dist_f, "dist_h": dist_h, "dist_o": dist_o,
            "retira": retira, "sh_f": sh_f, "sh_h": sh_h, "sh_o": sh_o,
            "bog_total": bog_total}


def validar_variante_c(D: Dict[str, Any], B: Dict[str, Any], bog: Dict[str, Any],
                       S: Dict[str, Any], C: Dict[str, Any]) -> None:
    """Revisa que la plata repartida sea exactamente igual a la que se quitó y que el total nacional siga en $62.078M."""
    print("\nVALIDACIONES VARIANTE C (fail-closed):")
    corr = C["corr"]
    dist, bog_total = C["dist"], C["bog_total"]

    print("[RECONCILIACION BOGOTA-ORIGEN] (COP, linea por linea):")
    print(f"  Extraido de CUNDINAMARCA (UNA vez, donde la variante B lo dejo plegado): "
          f"{money(bog_total)}")
    print(f"    = BogF {money(bog['F'])} + BogH {money(bog['H'])} + BogOtros {money(bog['Otros'])}")
    print(f"    matriz 'PROYECCION ORIGEN GS', fila BOGOTA 2027 (independiente): "
          f"{money(D['org_bog_matrix'])}")
    print("  Distribuido (UNA vez) por shares SIPSA "
          "(share_F x BogF + share_H x BogH + share_otros x BogOtros):")
    for k in corr.index:
        if float(dist[k]) != 0 or k == "CUNDINAMARCA":
            marca = ""
            if k == "CUNDINAMARCA":
                marca = (f"  (neto CUN: -{money0(bog_total)} extraido + "
                         f"{money0(float(dist[k]))} share propio devuelto = "
                         f"{money0(float(dist[k]) - bog_total)})")
            print(f"    {k:20s} share_F={C['sh_f'][k]:.6f} share_H={C['sh_h'][k]:.6f} "
                  f"share_otros={C['sh_o'][k]:.6f} -> dist={money(float(dist[k]))}{marca}")
    check(abs(float(dist.sum()) - bog_total) <= TOL_1,
          "Reconciliacion: suma distribuida == Bogota-origen extraido",
          f"distribuido={money(float(dist.sum()))} vs extraido={money(bog_total)}")
    check(abs(float(C["retira"].sum()) - bog_total) <= TOL_1,
          "Se remueve exactamente el Bogota-origen (solo de CUNDINAMARCA)",
          f"removido={money(float(C['retira'].sum()))}")

    check(abs(corr["Recaudo_corregido_C"].sum() - corr["Recaudo_corregido_B"].sum()) <= TOL_1,
          "Zero-sum: Suma Recaudo_corregido_C == Suma Recaudo_corregido_B",
          f"C={money(corr['Recaudo_corregido_C'].sum())} vs "
          f"B={money(corr['Recaudo_corregido_B'].sum())}")
    check(abs(corr["Recaudo_corregido_C"].sum() - RECAUDO_2027_TOTAL) <= TOL_1,
          "Suma Recaudo_corregido_C == total oficial (paridad base Fase 1a)",
          f"{money(corr['Recaudo_corregido_C'].sum())} vs {money(RECAUDO_2027_TOTAL)}")
    check(abs(corr["Piso_50_C"].sum() - PISO_50_TOTAL) <= TOL_1, "Suma Piso_50_C == mitad del total",
          f"{money(corr['Piso_50_C'].sum())} vs {money(PISO_50_TOTAL)}")
    check(abs(corr["GS_orig_variante_C"].sum() - corr["GS_orig_variante_B"].sum()) <= TOL_1,
          "Zero-sum del origen: Suma GS_orig_variante_C == Suma GS_orig_variante_B",
          f"C={money(corr['GS_orig_variante_C'].sum())} vs "
          f"B={money(corr['GS_orig_variante_B'].sum())}")

    camino2 = (corr["Recaudo_2027_oficial"]
               - B["remocion_B"].reindex(corr.index).fillna(0.0)
               + corr["GS_orig_variante_C"])
    dif2 = (corr["Recaudo_corregido_C"] - camino2).abs().max()
    check(dif2 <= TOL_CENT, "Recaudo_corregido_C == oficial - remocion_B + GS_orig_variante_C (por fila)",
          f"max|dif|={dif2:.6f}")

    check(abs(float(corr.loc["SAN ANDRES", "Recaudo_corregido_C"]
                    - corr.loc["SAN ANDRES", "Recaudo_corregido_B"])) <= TOL_1,
          "SAN ANDRES (fuera del universo): sin cambios en variante C",
          money(float(corr.loc['SAN ANDRES', 'Recaudo_corregido_C']
                      - corr.loc['SAN ANDRES', 'Recaudo_corregido_B'])))


# ── Revisión del Patrón Territorial ──────────────────────────────────────────

def patron(D: Dict[str, Any], B: Dict[str, Any], C: Dict[str, Any]) -> None:
    """Revisa si con la Variante C Antioquia vuelve a quedar por encima de Cundinamarca en el 50% legal."""
    corr = C["corr"]
    t5i = D["t5"].set_index(pd.Index([canon(d) for d in D["t5"]["Departamento"]]))
    piso_ant = float(corr.loc["ANTIOQUIA", "Piso_50_C"])
    piso_cun = float(corr.loc["CUNDINAMARCA", "Piso_50_C"])
    rec_ant = float(corr.loc["ANTIOQUIA", "Recaudo_corregido_C"])
    rec_cun = float(corr.loc["CUNDINAMARCA", "Recaudo_corregido_C"])

    print("\n" + "!" * 100)
    print("[PATRON ANTIOQUIA vs CUNDINAMARCA — SOLO REPORTE (no detiene el analisis)]")
    print(f"  t5 C7 (produccion vigente):   Total_Recibido CUNDINAMARCA="
          f"{money0(float(t5i.loc['CUNDINAMARCA', 'Total_Recibido']))}  ANTIOQUIA="
          f"{money0(float(t5i.loc['ANTIOQUIA', 'Total_Recibido']))}  "
          f"({'CUNDINAMARCA por encima: anomalia vigente' if float(t5i.loc['CUNDINAMARCA', 'Total_Recibido']) > float(t5i.loc['ANTIOQUIA', 'Total_Recibido']) else 'orden normal'})")
    print(f"  Variante B (hoy):  piso CUND={money(float(corr.loc['CUNDINAMARCA', 'Piso_50_B']))}  "
          f"ANT={money(float(corr.loc['ANTIOQUIA', 'Piso_50_B']))}  "
          f"-> [FAIL] (Cundinamarca por encima: el patron anomalo que motivó la variante C)")
    print(f"  Variante C:        corregido CUND={money(rec_cun)}  ANT={money(rec_ant)}")
    print(f"                     Piso_50_C CUND={money(piso_cun)}  ANT={money(piso_ant)}")
    veredicto = "PASS" if piso_ant > piso_cun else "FAIL"
    print(f"  >>> VEREDICTO Piso_50_C ANTIOQUIA > Piso_50_C CUNDINAMARCA: [{veredicto}]  "
          f"(dif ANT-CUN={money(piso_ant - piso_cun)})")
    print("!" * 100)


# ── Reportes y Guardado de Archivos ──────────────────────────────────────────

def resumen(D: Dict[str, Any], B: Dict[str, Any], bog: Dict[str, Any],
            S: Dict[str, Any], C: Dict[str, Any]) -> None:
    """Muestra en pantalla el resumen de resultados: principales proveedores y departamentos que ganan o pierden plata."""
    corr = C["corr"]
    disp = D["disp"]

    print("\n" + "=" * 100)
    print("RESUMEN")
    print("=" * 100)

    print(f"\n[MERCADO SIPSA DE BOGOTA] fuentes (toneladas {SIPSA_ANIOS[0]} / {SIPSA_ANIOS[1]}):")
    for f in S["fuentes"]:
        t = S["ton_fuente"][f]
        print(f"  {f:32s} {t[SIPSA_ANIOS[0]]:>12,.0f} {t[SIPSA_ANIOS[1]]:>12,.0f}  "
              f"prom={(t[SIPSA_ANIOS[0]] + t[SIPSA_ANIOS[1]]) / 2:>12,.1f}")

    print(f"\n[EVIDENCIA 2026 PARCIAL] (por eso se excluye; toneladas 2026 vs 2025, "
          f"mercado Bogota):")
    for g in sorted(S["ev25"]):
        v25, v26 = S["ev25"][g], S["ev26"][g]
        pct = v26 / v25 * 100 if v25 else float("nan")
        print(f"  {g:22s} 2026={v26:>12,.0f}  2025={v25:>12,.0f}  ({pct:.1f}% del anio completo)")

    print(f"\n[SHARES POR SLICE] top 5 origenes (universo 27, ventana "
          f"{SIPSA_ANIOS[0]}-{SIPSA_ANIOS[1]}):")
    for etiqueta, sl in S["slices"].items():
        top = sl["share"].sort_values(ascending=False).head(5)
        print(f"  {etiqueta}:")
        for d, v in top.items():
            print(f"    {disp.get(d, d):20s} share={v:.6f}  "
                  f"({v * 100:.2f}%)  ton_prom={ton1(float(sl['ton_prom'][d]))}")

    print(f"\n[BOGOTA-ORIGEN 2027] extraido de CUNDINAMARCA: {money(C['bog_total'])}")
    print(f"  BogF={money(bog['F'])}  BogH={money(bog['H'])}  BogOtros={money(bog['Otros'])} "
          f"({bog['Otros'] / C['bog_total'] * 100:.2f}% del slice)")
    top_prod = sorted(bog["bog_prod"].items(), key=lambda kv: -kv[1])[:5]
    print("  top 5 productos del slice (mapeo Fase 1a): " +
          ", ".join(f"{p}={money0(v)}" for p, v in top_prod))

    print("\n[CONTRASTE B -> C] por departamento (ordenado por delta_C, COP):")
    contraste = tabla_contraste(C)
    for _, r in contraste.iterrows():
        pct = ("n/a (B=0)" if float(r["Recaudo_corregido_B"]) == 0
               else f"{r['pct_C']:+.2f}%")
        print(f"  {r['Departamento']:20s} B={money0(r['Recaudo_corregido_B']):>15s}  "
              f"C={money0(r['Recaudo_corregido_C']):>15s}  "
              f"delta_C={money0(r['delta_C']):>15s}  ({pct})")

    sub = contraste[contraste["Departamento"] != "SAN ANDRES"]
    gan = sub.head(5)
    perd = sub[sub["delta_C"] < 0].sort_values("delta_C")
    print("  TOP 5 GANADORES: " + ", ".join(f"{r['Departamento']} {money0(r['delta_C'])}"
                                            for _, r in gan.iterrows()))
    print(f"  PERDEDORES (delta_C < 0): {len(perd)}: " +
          (", ".join(f"{r['Departamento']} {money0(r['delta_C'])}" for _, r in perd.iterrows())
           if len(perd) else "ninguno") +
          "  (todos los demas departamentos reciben share >= 0)")


def tabla_contraste(C: Dict[str, Any]) -> pd.DataFrame:
    """Genera la tabla comparativa de impacto presupuestal entre Variante B y Variante C por departamento."""
    corr = C["corr"].copy()
    delta = corr["Recaudo_corregido_C"] - corr["Recaudo_corregido_B"]
    base = corr["Recaudo_corregido_B"]
    pct = (delta / base.where(base > 0) * 100).fillna(0.0).round(4)
    tabla = pd.DataFrame({
        "Departamento": corr["Departamento"],
        "Recaudo_corregido_B": corr["Recaudo_corregido_B"].astype(float),
        "Recaudo_corregido_C": corr["Recaudo_corregido_C"].astype(float),
        "delta_C": delta.astype(float),
        "pct_C": pct.astype(float),
    })
    return tabla.sort_values("delta_C", ascending=False).reset_index(drop=True)


def tabla_shares(D: Dict[str, Any], S: Dict[str, Any]) -> pd.DataFrame:
    """Genera la tabla auditable de toneladas y porcentajes SIPSA por grupo de producto."""
    filas = []
    for etiqueta in (LABEL_H, LABEL_F, LABEL_AGGR):
        sl = S["slices"][etiqueta]
        orden = sl["share"].sort_values(ascending=False).index
        for d in orden:
            filas.append({"Grupo": etiqueta, "Departamento": D["disp"].get(d, d),
                          "ton_2024": float(sl["ton_2024"][d]),
                          "ton_2025": float(sl["ton_2025"][d]),
                          "ton_promedio": float(sl["ton_prom"][d]),
                          "share": float(sl["share"][d])})
        filas.append({"Grupo": etiqueta, "Departamento": "TOTAL",
                      "ton_2024": float(sl["ton_2024"].sum()),
                      "ton_2025": float(sl["ton_2025"].sum()),
                      "ton_promedio": float(sl["ton_prom"].sum()),
                      "share": float(sl["share"].sum())})
    return pd.DataFrame(filas)


def escribir_salidas(D: Dict[str, Any], C: Dict[str, Any], S: Dict[str, Any]) -> None:
    """Guarda los archivos CSV de resultados en 'data/results/analisis_gs/'."""
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    corr = C["corr"]
    cols = ["Departamento", "En_Universo_Modelo", "Recaudo_2027_oficial", "GS_dom_2027",
            "GS_orig_atribuido_2027", "GS_orig_variante_A", "GS_orig_variante_B",
            "GS_orig_variante_C", "Recaudo_corregido_A", "Recaudo_corregido_B",
            "Recaudo_corregido_C", "Piso_50_actual", "Piso_50_A", "Piso_50_B", "Piso_50_C",
            "delta_piso_A", "delta_piso_B", "delta_piso_C", "pct_A", "pct_B", "pct_C", "Nota"]
    p1 = OUT_DIR / "gs_correccion_2027_GS_C.csv"
    corr.reset_index(drop=True)[cols].to_csv(p1, index=False, encoding="utf-8-sig")
    p2 = OUT_DIR / "gs_sipsa_bogota_shares.csv"
    tabla_shares(D, S).to_csv(p2, index=False, encoding="utf-8-sig")
    p3 = OUT_DIR / "gs_contraste_B_vs_C.csv"
    tabla_contraste(C).to_csv(p3, index=False, encoding="utf-8-sig")
    print(f"\n[OK] CSVs escritos en {OUT_DIR}")
    for f in (p1, p2, p3):
        print(f"  {f}")


# ── Función Principal ────────────────────────────────────────────────────────

def main() -> None:
    """Ejecuta el análisis completo paso a paso."""
    D = load_all()
    validar_base(D)
    B = construir_base_B(D)
    validar_gs_y_paridad(D, B)
    bog = extraer_bogota(D)
    validar_bogota(D, B, bog)
    S = construir_shares(D)
    validar_shares(D, S)
    C = construir_variante_c(D, B, bog, S)
    validar_variante_c(D, B, bog, S, C)
    patron(D, B, C)
    resumen(D, B, bog, S, C)
    escribir_salidas(D, C, S)
    print("\n" + "=" * 100)
    print("NOTAS DE CALIDAD / ESTRUCTURA:")
    for n in [
        "El piso legal de produccion usa HOY la hoja 'Proyeccion_Recaudo_GS_B' (variante B "
        "aplicada desde 2026-09-30); este analisis NO toca produccion: las salidas son CSVs "
        "nuevos en data/results/analisis_gs/. La hoja oficial 'Proyeccion_Recaudo' "
        "(domicilio puro) se conserva como base de auditoria/rollback.",
        "El grupo SIPSA PLATANO se pliega en el slice FRUTA (el modelo consolida PLATANO/"
        "BANANO en frutas; mapeo Fase 1a y FRUTAS_KW de src/wrangling.py).",
        "BOGOTA como origen del abastecimiento de su propio mercado y el origen 'n.a.' se "
        "excluyen de los shares y se renormaliza (reportados con su tonelaje).",
        "2026 en SIPSA es parcial (~50% del tonelaje de 2025 en todos los grupos del mercado "
        "de Bogota): la ventana usa solo 2024+2025 (anios completos).",
        "CUNDINAMARCA pierde TODO el Bogota-origen y recupera solo su share SIPSA real "
        "(es el proveedor dominante de hortalizas del mercado de Bogota): el orden final "
        "ANT vs CUN es un veredicto de datos, no una promesa (ver bloque PATRON).",
    ]:
        print(f"  - {n}")
    print("=" * 100)


if __name__ == "__main__":
    try:
        main()
    except PermissionError as e:
        print(f"\nERROR: no se pudo leer un archivo (¿abierto en Excel?): {e}")
        print("Cierre el archivo e intente de nuevo.")
        sys.exit(1)
