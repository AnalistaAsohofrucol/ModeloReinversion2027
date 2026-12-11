"""
Genera el comparativo de la asignacion 2027 contra la ejecucion real 2026.

Fuentes:
  - data/results/05_asignacion_final.csv: asignacion 2027 oficial del
    pipeline (escenario 'completos'; generada por
    scripts/generar_entregable_final.py).
  - data/Control_modelo_2026.xlsx (hoja 'Control_modelo'): ejecucion real
    2026. La columna 'PNFH' es el PNFH real recibido en 2026; la fila 'Total'
    se excluye y los nombres de departamento se normalizan sin acentos para
    el join (mismo patron que scripts/generar_entregable_final.py).

Salida:
  - data/results/comparativo_asignacion_2027_vs_2026.xlsx, 3 hojas:
    * 'Comparativo_Inversion_Total' (B2:P33): comparativo de inversion total
      por departamento (15 columnas), ordenado por asignacion 2027
      descendente, con fila TOTAL con formulas =SUM(...) y validacion del
      cumplimiento del piso legal.
    * 'Comparativo_PNFH' (B2:M33): comparativo PNFH 2026 vs 2027 (12
      columnas), ordenado por PNFH 2027 descendente, con desglose
      Piso/Equidad/Fomento y diagnostico tecnico por reglas.
    * 'Resumen_Ejecutivo': KPIs de bolsas (2026 vs 2027) y los 4 factores
      arquitectonicos, con todas las cifras recalculadas desde las fuentes.

Definiciones (las mismas del archivo original):
  - Asignacion Total 2027 = Fitosanitario + Proyectos + PNFH + Otros/Alianzas
    (se toma Total_Recibido del CSV 05 y se verifica contra esa suma,
    fail-closed).
  - Part. (%) = valor / suma nacional de la columna (2026 y 2027 separados).
  - Diferencia (p.p.) = Part. 2027 - Part. 2026 (puntos porcentuales).
  - Variacion (%) = diferencia / valor 2026; si el valor 2026 es 0 y hay
    crecimiento se reporta 100% (1.0), como en el original.
  - Diagnostico tecnico (hoja PNFH): texto generado por REGLAS (nuevo
    beneficiario / crecimiento / ajuste a la baja). El original contenia
    textos redactados a mano con cifras de una corrida anterior (algunos
    inconsistentes con sus propias hojas); no son reproducibles literalmente.

El 'Resumen_Ejecutivo' recalcula los KPIs y los 4 factores desde las fuentes
actuales (los numeros del original estaban desactualizados). El detalle de la
descentralizacion GS (retenciones por sede fiscal y participaciones SIPSA por
departamento) vive en results/trazabilidad_recaudo_gs_2027.xlsx y se cita
como referencia: no es derivable de las dos fuentes de este script.

Verificaciones fail-closed (no se escribe nada si fallan): universo de 27
departamentos en ambas fuentes, join completo contra Control 2026, cierre
PNFH_Total = Piso + Equidad + Fomento, cierre Total_Recibido = Fito +
Proyectos + PNFH + Otros, y sumas de participaciones = 1.

Uso (desde la raiz del repositorio):
    python scripts/generar_comparativo_asignacion.py
"""

import sys
import unicodedata
from pathlib import Path

import sys as _sys
from pathlib import Path as _Path
_sys.path.insert(0, str(_Path(__file__).resolve().parents[1]))
from src.config import N_DEPTOS_MODELO, EXCLUDED_SIN_RECAUDO  # noqa: E402
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

BASE = Path(__file__).resolve().parent.parent
RUTA_ASIGNACION = BASE / "data" / "results" / "05_asignacion_final.csv"
RUTA_CONTROL = BASE / "data" / "Control_modelo_2026.xlsx"
RUTA_SALIDA = BASE / "data" / "results" / "comparativo_asignacion_2027_vs_2026.xlsx"
RUTA_TRAZABILIDAD_GS = BASE / "results" / "trazabilidad_recaudo_gs_2027.xlsx"

HOJA_CONTROL = "Control_modelo"
DEPTOS_ESPERADOS = N_DEPTOS_MODELO
# El Control 2026 conserva a los departamentos que salieron del modelo (Guaviare).
DEPTOS_CONTROL_2026 = N_DEPTOS_MODELO + len(EXCLUDED_SIN_RECAUDO)
TOLERANCIA_COP = 1.0     # COP: absorbe redondeos del CSV al peso
TOLERANCIA_SHARE = 1e-9

COLUMNAS_REQUERIDAS = [
    "Departamento", "Inv_Real_2026", "Recaudo_2027", "Piso_Legal_50",
    "Fito_Asignado", "Proyectos_Asignado", "PNFH_Piso", "PNFH_Equidad",
    "PNFH_Fomento", "PNFH_Total", "Otros_Alianzas", "Total_Recibido",
    "Cumple_Piso",
]

# ── Layout (identico al archivo original) ────────────────────────────────────
FILA_TITULO = 2
FILA_SUBTITULO = 3
FILA_ENCABEZADO = 5
FILA_DATOS = 6

FUENTE = "Calibri"
COLOR_TITULO = "1B365D"
COLOR_SUBTITULO = "555555"
COLOR_ENCAB_TOTAL = "1B365D"
COLOR_ENCAB_PNFH = "1E5631"
COLOR_TOTAL = "EAECEE"

FMT_MONEDA = "$#,##0"
FMT_PCT = "0.00%"
FMT_DIF = '$#,##0;($#,##0);"-"'
FMT_VAR = "+0.00%;-0.00%;0.00%"
FMT_PP = "+0.00% p.p.;-0.00% p.p.;0.00% p.p."
FMT_TEXTO = "@"

TITULO_TOTAL = "ASOHOFRUCOL - FONDO NACIONAL DE FOMENTO HORTOFRUTÍCOLA"
SUBTITULO_TOTAL = (
    "Comparativo de Inversión Total Departamental: Asignación Modelo 2027 "
    "vs. Inversión Real Recibida 2026"
)
TITULO_PNFH = "ASOHOFRUCOL - PROGRAMA NACIONAL DE FOMENTO HORTOFRUTÍCOLA (PNFH)"
SUBTITULO_PNFH = (
    "Comparativo PNFH Departamental: Asignación Modelo 2027 vs. PNFH Real "
    "Recibido 2026"
)
TITULO_RESUMEN = "ASOHOFRUCOL - BALANCE GENERAL DE ASIGNACIÓN 2027 VS 2026"
SUBTITULO_RESUMEN = (
    "Síntesis de Indicadores Clave (KPIs), Factores Arquitectónicos y "
    "Análisis de Sensibilidad"
)
ENCABEZADO_FACTORES = (
    "FACTORES ARQUITECTÓNICOS QUE EXPLICAN LAS VARIACIONES 2027 VS. 2026"
)

# (encabezado, formato, alineacion) por columna, desde B.
HOJA_TOTAL_COLUMNAS = [
    ("Departamento", FMT_TEXTO, "left"),
    ("Inv. Real Recibida 2026 ($)", FMT_MONEDA, "right"),
    ("Part. 2026 (%)", FMT_PCT, "right"),
    ("Asignación Total 2027 ($)", FMT_MONEDA, "right"),
    ("Part. 2027 (%)", FMT_PCT, "right"),
    ("Diferencia Neta ($)", FMT_DIF, "right"),
    ("Variación (%)", FMT_VAR, "right"),
    ("Diferencia (p.p.)", FMT_PP, "right"),
    ("Recaudo 2027 GS ($)", FMT_MONEDA, "right"),
    ("Piso Legal 50% ($)", FMT_MONEDA, "right"),
    ("Fitosanitario 2027 ($)", FMT_MONEDA, "right"),
    ("Proyectos 2027 ($)", FMT_MONEDA, "right"),
    ("PNFH 2027 ($)", FMT_MONEDA, "right"),
    ("Otros/Alianzas 2027 ($)", FMT_MONEDA, "right"),
    ("Cumple Piso", FMT_TEXTO, "center"),
]

HOJA_PNFH_COLUMNAS = [
    ("Departamento", FMT_TEXTO, "left"),
    ("PNFH Real Recibido 2026 ($)", FMT_MONEDA, "right"),
    ("Part. PNFH 2026 (%)", FMT_PCT, "right"),
    ("PNFH Total Asignado 2027 ($)", FMT_MONEDA, "right"),
    ("Part. PNFH 2027 (%)", FMT_PCT, "right"),
    ("Diferencia PNFH ($)", FMT_DIF, "right"),
    ("Variación (%)", FMT_VAR, "right"),
    ("Diferencia (p.p.)", FMT_PP, "right"),
    ("PNFH Piso Legal 2027 ($)", FMT_MONEDA, "right"),
    ("PNFH Equidad 2027 ($)", FMT_MONEDA, "right"),
    ("PNFH Fomento 2027 ($)", FMT_MONEDA, "right"),
    ("Diagnóstico Técnico / Causa del Cambio", FMT_TEXTO, "left"),
]

# Anchos de columna medidos del archivo original.
ANCHOS_TOTAL = {
    "A": 4, "B": 22, "C": 31, "D": 25, "E": 29, "F": 25, "G": 23, "H": 24,
    "I": 26, "J": 23, "K": 22, "L": 26, "M": 22, "N": 22, "O": 27, "P": 15,
}
ANCHOS_PNFH = {
    "A": 4, "B": 23, "C": 31, "D": 25, "E": 32, "F": 26, "G": 23, "H": 24,
    "I": 26, "J": 28, "K": 25, "L": 25, "M": 127,
}

# Fila TOTAL: (letra, spec) donde "suma" es =SUM(...), las cadenas con "=" son
# plantillas con {r} = fila total, y "texto" se resuelve con el dict textos.
FILA_TOTAL_INVERSION = [
    ("B", "texto"), ("C", "suma"), ("D", "suma"), ("E", "suma"),
    ("F", "suma"), ("G", "=E{r}-C{r}"), ("H", "=(E{r}-C{r})/C{r}"),
    ("I", "=F{r}-D{r}"), ("J", "suma"), ("K", "suma"), ("L", "suma"),
    ("M", "suma"), ("N", "suma"), ("O", "suma"), ("P", "texto"),
]
FILA_TOTAL_PNFH = [
    ("B", "texto"), ("C", "suma"), ("D", "suma"), ("E", "suma"),
    ("F", "suma"), ("G", "=E{r}-C{r}"), ("H", "=(E{r}-C{r})/C{r}"),
    ("I", "=F{r}-D{r}"), ("J", "suma"), ("K", "suma"), ("L", "suma"),
    ("M", "texto"),
]


def money(x):
    return f"${x:,.0f}" if pd.notna(x) else ""


def strip_accents(s):
    """Elimina acentos de un string (para normalizar claves de join)."""
    if not isinstance(s, str):
        return s
    nfkd = unicodedata.normalize("NFKD", s)
    return "".join(c for c in nfkd if not unicodedata.category(c).startswith("M"))


def clave_depto(s):
    """Clave normalizada de departamento (sin acentos, mayusculas)."""
    return strip_accents(str(s)).upper().strip()


# ── Carga de fuentes (fail-closed) ──────────────────────────────────────────

def cargar_asignacion():
    """Carga el CSV 05 y valida archivo, columnas y universo."""
    if not RUTA_ASIGNACION.exists():
        raise FileNotFoundError(
            f"No existe {RUTA_ASIGNACION}: ejecute primero el pipeline "
            f"(scripts/generar_entregable_final.py) para producir la "
            f"asignacion final."
        )
    df = pd.read_csv(RUTA_ASIGNACION, encoding="utf-8-sig")
    faltan = [c for c in COLUMNAS_REQUERIDAS if c not in df.columns]
    if faltan:
        raise ValueError(
            f"{RUTA_ASIGNACION} no contiene las columnas requeridas "
            f"{faltan}; columnas presentes: {list(df.columns)}"
        )
    if len(df) != DEPTOS_ESPERADOS:
        raise ValueError(
            f"{RUTA_ASIGNACION}: se esperaban {DEPTOS_ESPERADOS} "
            f"departamentos, hay {len(df)}"
        )
    return df


def cargar_pnfh_2026():
    """Serie PNFH real 2026 indexada por clave de departamento.

    Excluye la fila 'Total' del Control (que aparece entremedio de los
    departamentos) y valida el universo de 27 departamentos.
    """
    if not RUTA_CONTROL.exists():
        raise FileNotFoundError(f"No existe {RUTA_CONTROL}")
    ctrl = pd.read_excel(RUTA_CONTROL, sheet_name=HOJA_CONTROL)
    faltan = [c for c in ("Departamento", "PNFH") if c not in ctrl.columns]
    if faltan:
        raise ValueError(
            f"{RUTA_CONTROL} (hoja '{HOJA_CONTROL}') no contiene las "
            f"columnas {faltan}; columnas presentes: {list(ctrl.columns)}"
        )
    ctrl = ctrl[
        ctrl["Departamento"].astype(str).str.strip().str.lower() != "total"
    ].copy()
    serie = pd.Series(
        pd.to_numeric(ctrl["PNFH"], errors="coerce").fillna(0.0).to_numpy(),
        index=ctrl["Departamento"].map(clave_depto),
        name="PNFH_2026",
    )
    if serie.index.duplicated().any():
        repetidos = serie.index[serie.index.duplicated()].tolist()
        raise ValueError(f"{RUTA_CONTROL}: departamentos duplicados {repetidos}")
    if len(serie) != DEPTOS_CONTROL_2026:
        raise ValueError(
            f"{RUTA_CONTROL}: se esperaban {DEPTOS_CONTROL_2026} departamentos "
            f"(sin la fila Total), hay {len(serie)}"
        )
    return serie


# ── Construccion de las hojas de datos ──────────────────────────────────────

def _variacion(dif, base):
    """Variacion % = dif / base; si base = 0: 100% si hay crecimiento, si no 0."""
    base_segura = base.mask(base <= 0)
    return np.where(base > 0, dif / base_segura, np.where(dif > 0, 1.0, 0.0))


def construir_comparativo_total(asig):
    """Hoja 'Comparativo_Inversion_Total' (ordenada por asignacion 2027 desc)."""
    df = pd.DataFrame({
        "Departamento": asig["Departamento"],
        "Inv. Real Recibida 2026 ($)": asig["Inv_Real_2026"],
        "Asignación Total 2027 ($)": asig["Total_Recibido"],
        "Recaudo 2027 GS ($)": asig["Recaudo_2027"],
        "Piso Legal 50% ($)": asig["Piso_Legal_50"],
        "Fitosanitario 2027 ($)": asig["Fito_Asignado"],
        "Proyectos 2027 ($)": asig["Proyectos_Asignado"],
        "PNFH 2027 ($)": asig["PNFH_Total"],
        "Otros/Alianzas 2027 ($)": asig["Otros_Alianzas"],
        "Cumple Piso": asig["Cumple_Piso"],
    })
    suma_26 = df["Inv. Real Recibida 2026 ($)"].sum()
    suma_27 = df["Asignación Total 2027 ($)"].sum()
    df["Part. 2026 (%)"] = df["Inv. Real Recibida 2026 ($)"] / suma_26
    df["Part. 2027 (%)"] = df["Asignación Total 2027 ($)"] / suma_27
    df["Diferencia Neta ($)"] = (
        df["Asignación Total 2027 ($)"] - df["Inv. Real Recibida 2026 ($)"]
    )
    df["Variación (%)"] = _variacion(
        df["Diferencia Neta ($)"], df["Inv. Real Recibida 2026 ($)"]
    )
    df["Diferencia (p.p.)"] = df["Part. 2027 (%)"] - df["Part. 2026 (%)"]
    columnas = [enc for enc, _f, _a in HOJA_TOTAL_COLUMNAS]
    return df[columnas].sort_values(
        "Asignación Total 2027 ($)", ascending=False, kind="mergesort"
    ).reset_index(drop=True)


def diagnostico_pnfh(pnfh_2026, pnfh_2027):
    """Diagnostico tecnico por reglas (categorias del archivo original)."""
    dif = pnfh_2027 - pnfh_2026
    if pnfh_2026 == 0 and pnfh_2027 > 0:
        return ("Nuevo beneficiario PNFH en 2027 vía piso legal o "
                "asignación de modelo.")
    if pnfh_2026 == 0 and pnfh_2027 == 0:
        return "Sin asignación PNFH en 2026 ni en 2027."
    if dif > 0:
        return (f"Crecimiento positivo (+${dif / 1e6:,.0f}M) por balance "
                f"favorable entre Piso y Equidad.")
    if dif < 0:
        return (f"Ajuste a la baja (-${abs(dif) / 1e6:,.0f}M) debido a "
                f"restricción presupuestal y compresión de equidad.")
    return "Asignación PNFH sin cambios frente a 2026."


def construir_comparativo_pnfh(asig, pnfh_2026):
    """Hoja 'Comparativo_PNFH' (ordenada por PNFH 2027 desc)."""
    claves = asig["Departamento"].map(clave_depto)
    p26 = claves.map(pnfh_2026)
    if p26.isna().any():
        faltantes = asig.loc[p26.isna().to_numpy(), "Departamento"].tolist()
        raise ValueError(
            f"{RUTA_CONTROL} (hoja '{HOJA_CONTROL}') no cubre los "
            f"departamentos {faltantes}: join incompleto contra la "
            f"asignacion 2027."
        )
    df = pd.DataFrame({
        "Departamento": asig["Departamento"].to_numpy(),
        "PNFH Real Recibido 2026 ($)": p26.to_numpy(dtype=float),
        "PNFH Total Asignado 2027 ($)": asig["PNFH_Total"].to_numpy(),
        "PNFH Piso Legal 2027 ($)": asig["PNFH_Piso"].to_numpy(),
        "PNFH Equidad 2027 ($)": asig["PNFH_Equidad"].to_numpy(),
        "PNFH Fomento 2027 ($)": asig["PNFH_Fomento"].to_numpy(),
    })
    suma_26 = df["PNFH Real Recibido 2026 ($)"].sum()
    suma_27 = df["PNFH Total Asignado 2027 ($)"].sum()
    df["Part. PNFH 2026 (%)"] = df["PNFH Real Recibido 2026 ($)"] / suma_26
    df["Part. PNFH 2027 (%)"] = df["PNFH Total Asignado 2027 ($)"] / suma_27
    df["Diferencia PNFH ($)"] = (
        df["PNFH Total Asignado 2027 ($)"] - df["PNFH Real Recibido 2026 ($)"]
    )
    df["Variación (%)"] = _variacion(
        df["Diferencia PNFH ($)"], df["PNFH Real Recibido 2026 ($)"]
    )
    df["Diferencia (p.p.)"] = (
        df["Part. PNFH 2027 (%)"] - df["Part. PNFH 2026 (%)"]
    )
    df["Diagnóstico Técnico / Causa del Cambio"] = [
        diagnostico_pnfh(a, b)
        for a, b in zip(df["PNFH Real Recibido 2026 ($)"],
                        df["PNFH Total Asignado 2027 ($)"])
    ]
    columnas = [enc for enc, _f, _a in HOJA_PNFH_COLUMNAS]
    return df[columnas].sort_values(
        "PNFH Total Asignado 2027 ($)", ascending=False, kind="mergesort"
    ).reset_index(drop=True)


# ── Verificaciones fail-closed ──────────────────────────────────────────────

def verificar(asig, hoja_total, hoja_pnfh, pnfh_2026):
    """Checks de universo, joins y cierres. Devuelve filas (Check, Valor, OK)."""
    filas = []

    filas.append((
        f"Asignacion 2027: departamentos = {DEPTOS_ESPERADOS}",
        str(len(asig)), len(asig) == DEPTOS_ESPERADOS,
    ))
    filas.append((
        f"Control 2026: departamentos = {DEPTOS_CONTROL_2026}",
        str(len(pnfh_2026)), len(pnfh_2026) == DEPTOS_CONTROL_2026,
    ))

    dif_pnfh = (
        asig["PNFH_Total"]
        - (asig["PNFH_Piso"] + asig["PNFH_Equidad"] + asig["PNFH_Fomento"])
    ).abs().max()
    filas.append((
        "PNFH_Total = Piso + Equidad + Fomento (max |dif| COP)",
        f"{dif_pnfh:.3e}", dif_pnfh <= TOLERANCIA_COP,
    ))

    componentes = (
        asig["Fito_Asignado"] + asig["Proyectos_Asignado"]
        + asig["PNFH_Total"] + asig["Otros_Alianzas"]
    )
    dif_total = (asig["Total_Recibido"] - componentes).abs().max()
    filas.append((
        "Total_Recibido = Fito + Proyectos + PNFH + Otros (max |dif| COP)",
        f"{dif_total:.3e}", dif_total <= TOLERANCIA_COP,
    ))

    suma_nacional = abs(asig["Total_Recibido"].sum() - componentes.sum())
    filas.append((
        "Cierre nacional de la bolsa 2027 (dif COP)",
        f"{suma_nacional:.3e}", suma_nacional <= TOLERANCIA_COP,
    ))

    for etiqueta, serie in (
        ("Part. 2026", hoja_total["Part. 2026 (%)"]),
        ("Part. 2027", hoja_total["Part. 2027 (%)"]),
        ("Part. PNFH 2026", hoja_pnfh["Part. PNFH 2026 (%)"]),
        ("Part. PNFH 2027", hoja_pnfh["Part. PNFH 2027 (%)"]),
    ):
        suma = serie.sum()
        filas.append((
            f"Suma {etiqueta} = 1", f"{suma:.12f}",
            abs(suma - 1.0) <= TOLERANCIA_SHARE,
        ))

    orden_total = hoja_total["Asignación Total 2027 ($)"].is_monotonic_decreasing
    filas.append((
        "Hoja inversion ordenada por asignacion 2027 descendente",
        str(orden_total), bool(orden_total),
    ))
    orden_pnfh = hoja_pnfh["PNFH Total Asignado 2027 ($)"].is_monotonic_decreasing
    filas.append((
        "Hoja PNFH ordenada por PNFH 2027 descendente",
        str(orden_pnfh), bool(orden_pnfh),
    ))
    return filas


# ── Resumen ejecutivo (KPIs + factores) ─────────────────────────────────────

def construir_resumen(asig, pnfh_2026):
    """Devuelve (kpis, secciones, cifras) con todo calculado desde fuentes."""
    bolsa_26 = float(asig["Inv_Real_2026"].sum())
    bolsa_27 = float(asig["Total_Recibido"].sum())
    crecimiento = bolsa_27 - bolsa_26
    pnfh_26 = float(pnfh_2026.sum())
    pnfh_27 = float(asig["PNFH_Total"].sum())
    fito = float(asig["Fito_Asignado"].sum())
    proyectos = float(asig["Proyectos_Asignado"].sum())
    otros = float(asig["Otros_Alianzas"].sum())
    pct_bolsa = (bolsa_27 / bolsa_26 - 1) * 100 if bolsa_26 > 0 else 0.0
    pct_pnfh = (pnfh_27 / pnfh_26 - 1) * 100 if pnfh_26 > 0 else 0.0

    def cop(v):
        return f"${v:,.0f} COP"

    kpis = [
        # (fila de etiqueta, columna inicial, etiqueta, valor, subtitulo)
        (5, 2, "Bolsa Total Inversión 2026", cop(bolsa_26),
         "Ejecución histórica real"),
        (5, 5, "Bolsa Total Asignada 2027", cop(bolsa_27),
         f"Presupuesto disponible (+{pct_bolsa:.2f}%)"),
        (5, 8, "Crecimiento Neto Bolsa", cop(crecimiento),
         f"+${crecimiento / 1e9:.3f}B adicionales a nivel país"),
        (5, 11, "Bolsa PNFH 2026", cop(pnfh_26), "Base histórica PNFH"),
        (9, 2, "Bolsa PNFH 2027", cop(pnfh_27),
         f"Asignación modelo PNFH (+{pct_pnfh:.2f}%)"),
        (9, 5, "Fitosanitario Comprometido 2027", cop(fito),
         "Compromiso previo asignado"),
        (9, 8, "Proyectos Comprometidos 2027", cop(proyectos),
         "Compromiso previo asignado"),
        (9, 11, "Otros / Alianzas 2027", cop(otros),
         "Compromiso previo asignado"),
    ]

    # PNFH 2026 alineado con la asignacion (join ya validado).
    p26 = asig["Departamento"].map(clave_depto).map(pnfh_2026).to_numpy(dtype=float)

    # Factor 1: piso legal del departamento con mayor piso.
    orden_piso = asig.sort_values("Piso_Legal_50", ascending=False)
    top_piso = orden_piso.iloc[0]
    pnfh_26_top = float(p26[orden_piso.index[0]])
    if top_piso["Fito_Asignado"] <= 0:
        frase_fito = "Al no tener Fitosanitario asignado en 2027,"
    else:
        frase_fito = (f"Con un Fitosanitario asignado de "
                      f"${top_piso['Fito_Asignado'] / 1e9:.2f}B,")
    vnd_top = 2.0 * float(top_piso["Piso_Legal_50"])
    sec_1 = (
        "La ley exige que cada departamento reciba como mínimo el 50% de los "
        "recursos recaudados en su región. Con la corrección de Grandes "
        "Superficies (GS) y el recalculo de recaudo por origen vía SIPSA, "
        f"{top_piso['Departamento']} proyecta un recaudo de "
        f"${top_piso['Recaudo_2027'] / 1e6:,.0f} millones, lo que fija un "
        "valor neto disponible (base del piso legal) de "
        f"${vnd_top / 1e6:,.0f} millones y un piso legal ineludible de "
        f"${top_piso['Piso_Legal_50'] / 1e6:,.0f} millones. {frase_fito} "
        "el modelo debió asignar "
        f"${top_piso['PNFH_Piso'] / 1e6:,.0f} millones en PNFH Piso para "
        "cumplir la ley, explicando su salto de "
        f"${pnfh_26_top / 1e9:.2f}B a ${top_piso['PNFH_Total'] / 1e9:.2f}B "
        "en PNFH."
    )

    # Factor 2: compresion de la bolsa flexible de equidad.
    top2_piso = orden_piso.iloc[1]
    equidad_total = float(asig["PNFH_Equidad"].sum())
    contraccion = asig["PNFH_Total"].to_numpy() - p26
    orden_contra = np.argsort(contraccion)  # mas negativo primero
    ejemplos = [asig.iloc[i] for i in orden_contra[:3]]
    ej_p26 = [p26[i] for i in orden_contra[:3]]
    e1, e2, e3 = ejemplos
    sec_2 = (
        f"En un esquema de bolsa cerrada (${bolsa_27 / 1e9:.3f}B), cuando "
        f"los pisos legales de {top_piso['Departamento']} "
        f"(${top_piso['Piso_Legal_50'] / 1e9:.2f}B) y "
        f"{top2_piso['Departamento']} "
        f"(${top2_piso['Piso_Legal_50'] / 1e9:.2f}B) absorben una fracción "
        "tan grande del presupuesto, la bolsa residual de equidad nacional "
        f"se comprime a ${equidad_total / 1e6:,.0f} millones. Departamentos "
        "con recaudo moderado pero alta inversión histórica como "
        f"{e1['Departamento']} (${e1['Inv_Real_2026'] / 1e9:.2f}B en 2026 -> "
        f"${e1['Total_Recibido'] / 1e9:.2f}B en 2027; PNFH: "
        f"${ej_p26[0] / 1e9:.2f}B -> ${e1['PNFH_Total'] / 1e9:.2f}B), "
        f"{e2['Departamento']} y {e3['Departamento']} experimentan caídas "
        "debido a que su asignación de equidad no alcanza a igualar la "
        "discrecionalidad histórica de 2026."
    )

    # Factor 3: viabilidad de la restriccion PNFH_2027 >= PNFH_2026.
    deficit = np.clip(p26 - asig["PNFH_Total"].to_numpy(), 0.0, None)
    inyeccion = float(deficit.sum())
    n_deficitarios = int((deficit > 0).sum())
    equidad_ganadores = float(
        asig.loc[contraccion > 0, "PNFH_Equidad"].sum()
    )
    if n_deficitarios > 0 and inyeccion > equidad_ganadores:
        deficit_estructural = inyeccion - equidad_ganadores
        sec_3 = (
            "Garantizar que ningún departamento pierda PNFH frente a 2026 "
            f"requiere una inyección adicional de ${inyeccion / 1e6:,.0f} "
            f"millones de pesos en los {n_deficitarios} departamentos "
            "deficitarios. Sin embargo, toda la bolsa flexible de equidad de "
            f"los departamentos ganadores apenas suma "
            f"${equidad_ganadores / 1e6:,.0f} millones. Por tanto, existe un "
            f"déficit estructural irreductible de "
            f"${deficit_estructural / 1e6:,.0f} millones que hace que dicha "
            "restricción sea matemáticamente imposible sin romper el piso "
            "legal del 50% o sobrepasar el presupuesto nacional."
        )
    elif n_deficitarios > 0:
        margen = equidad_ganadores - inyeccion
        sec_3 = (
            "Garantizar que ningún departamento pierde PNFH frente a 2026 "
            f"requiere una inyección adicional de ${inyeccion / 1e6:,.0f} "
            f"millones de pesos en los {n_deficitarios} departamentos "
            "deficitarios. La bolsa flexible de equidad de los departamentos "
            f"ganadores suma ${equidad_ganadores / 1e6:,.0f} millones, por "
            "lo que en agregado la restricción PNFH_2027 >= PNFH_2026 sí es "
            f"viable en la corrida vigente (margen de "
            f"${margen / 1e6:,.0f} millones), siempre que no se rompa el "
            "piso legal del 50% al redistribuir."
        )
    else:
        sec_3 = (
            "Con la asignacion vigente ningun departamento pierde PNFH "
            "frente a 2026, por lo que la restriccion PNFH_2027 >= PNFH_2026 "
            "se cumple sin inyeccion adicional."
        )

    # El titulo del factor 3 depende del veredicto de los datos vigentes
    # (con la corrida original el veredicto era de inviabilidad).
    if n_deficitarios > 0 and inyeccion > equidad_ganadores:
        titulo_sec_3 = ("3. Demostración de Inviabilidad de la Restricción "
                        "'PNFH_2027 >= PNFH_2026':")
    elif n_deficitarios > 0:
        titulo_sec_3 = ("3. Viabilidad de la Restricción "
                        "'PNFH_2027 >= PNFH_2026':")
    else:
        titulo_sec_3 = ("3. Cumplimiento de la Restricción "
                        "'PNFH_2027 >= PNFH_2026':")

    # Factor 4: descentralizacion GS (detalle citado, no derivable de las
    # fuentes de este script).
    sec_4 = (
        "La trazabilidad de GS demostró que las retenciones de Grandes "
        "Superficies centralizadas en sedes fiscales se redistribuyeron "
        "transparentemente a las cuencas productoras reales usando la "
        "participación SIPSA, corrigiendo la distorsión del domicilio fiscal "
        "y robusteciendo los recaudos en origen. El detalle por cadena, por "
        "Corabastos y por departamento vive en "
        f"{RUTA_TRAZABILIDAD_GS.relative_to(BASE).as_posix()} (hojas "
        "'Consolidado_Recaudo_GS' y 'Trazabilidad_Detallada_GS')."
    )

    secciones = [
        (15, "1. Cumplimiento Mandatorio del Piso Legal (Ley 118/1994, Art. 8):", sec_1),
        (19, "2. Compresión de la Bolsa Flexible de Equidad Nacional:", sec_2),
        (23, titulo_sec_3, sec_3),
        (27, "4. Descentralización de Grandes Superficies (GS):", sec_4),
    ]

    cifras = {
        "bolsa_26": bolsa_26, "bolsa_27": bolsa_27, "crecimiento": crecimiento,
        "pct_bolsa": pct_bolsa, "pnfh_26": pnfh_26, "pnfh_27": pnfh_27,
        "pct_pnfh": pct_pnfh, "fito": fito, "proyectos": proyectos,
        "otros": otros,
    }
    return kpis, secciones, cifras


# ── Escritura del xlsx ──────────────────────────────────────────────────────

def _valor_nativo(v):
    """Convierte tipos numpy a tipos nativos para openpyxl."""
    if isinstance(v, (bool, np.bool_)):
        return bool(v)
    if isinstance(v, np.integer):
        return int(v)
    if isinstance(v, np.floating):
        return float(v)
    return v


def escribir_hoja(ws, titulo, subtitulo, df, columnas, anchos,
                  color_encabezado, fila_total, textos_total):
    """Escribe una hoja comparativa con el layout del archivo original.

    Layout: fila 1 vacia; B2 titulo; B3 subtitulo; fila 4 vacia; fila 5
    encabezados (desde B); datos desde la fila 6; fila TOTAL al final con
    formulas =SUM(...) y textos de cierre.
    """
    for letra, ancho in anchos.items():
        ws.column_dimensions[letra].width = float(ancho)

    celda = ws.cell(row=FILA_TITULO, column=2, value=titulo)
    celda.font = Font(bold=True, size=14, color=COLOR_TITULO, name=FUENTE)
    celda = ws.cell(row=FILA_SUBTITULO, column=2, value=subtitulo)
    celda.font = Font(italic=True, size=10, color=COLOR_SUBTITULO, name=FUENTE)

    for j, (encabezado, _fmt, halign) in enumerate(columnas):
        celda = ws.cell(row=FILA_ENCABEZADO, column=2 + j, value=encabezado)
        celda.font = Font(bold=True, size=10, color="FFFFFF", name=FUENTE)
        celda.fill = PatternFill(fill_type="solid", fgColor=color_encabezado)
        celda.alignment = Alignment(
            wrap_text=True, vertical="center", horizontal=halign
        )
        celda.number_format = FMT_TEXTO

    primera = FILA_DATOS
    ultima = FILA_DATOS + len(df) - 1
    borde_datos = Border(bottom=Side(style="thin"))

    for i in range(len(df)):
        fila = df.iloc[i]
        for j, (_enc, fmt, halign) in enumerate(columnas):
            celda = ws.cell(
                row=primera + i, column=2 + j, value=_valor_nativo(fila.iloc[j])
            )
            celda.font = Font(size=10, name=FUENTE)
            celda.alignment = Alignment(vertical="center", horizontal=halign)
            celda.number_format = fmt
            celda.border = borde_datos

    fila_total_idx = ultima + 1
    borde_total = Border(bottom=Side(style="double"))
    for j, (letra, spec) in enumerate(fila_total):
        if spec == "suma":
            valor = f"=SUM({letra}{primera}:{letra}{ultima})"
            fmt = columnas[j][1]
        elif spec.startswith("="):
            valor = spec.format(r=fila_total_idx)
            fmt = columnas[j][1]
        else:  # "texto"
            valor = textos_total[letra]
            fmt = FMT_TEXTO
        celda = ws.cell(row=fila_total_idx, column=2 + j, value=valor)
        celda.font = Font(bold=True, size=10, name=FUENTE)
        celda.fill = PatternFill(fill_type="solid", fgColor=COLOR_TOTAL)
        celda.alignment = Alignment(vertical="center", horizontal=columnas[j][2])
        celda.number_format = fmt
        celda.border = borde_total


def escribir_resumen(ws, kpis, secciones):
    """Escribe la hoja 'Resumen_Ejecutivo' (grid de KPIs + 4 factores)."""
    ws.column_dimensions["A"].width = 4
    for letra in "BCDEFGHIJKLMN":
        ws.column_dimensions[letra].width = 16

    celda = ws.cell(row=2, column=2, value=TITULO_RESUMEN)
    celda.font = Font(bold=True, size=14, color=COLOR_TITULO, name=FUENTE)
    celda = ws.cell(row=3, column=2, value=SUBTITULO_RESUMEN)
    celda.font = Font(italic=True, size=10, color=COLOR_SUBTITULO, name=FUENTE)

    for fila, col_ini, etiqueta, valor, subtitulo in kpis:
        specs = (
            (fila, etiqueta,
             Font(bold=True, size=9, color=COLOR_SUBTITULO, name=FUENTE)),
            (fila + 1, valor,
             Font(bold=True, size=13, color=COLOR_TITULO, name=FUENTE)),
            (fila + 2, subtitulo,
             Font(italic=True, size=10, color=COLOR_SUBTITULO, name=FUENTE)),
        )
        for r, texto, fuente in specs:
            celda = ws.cell(row=r, column=col_ini, value=texto)
            celda.font = fuente
            celda.alignment = Alignment(vertical="center", horizontal="center")
            ws.merge_cells(
                start_row=r, start_column=col_ini,
                end_row=r, end_column=col_ini + 2,
            )

    celda = ws.cell(row=14, column=2, value=ENCABEZADO_FACTORES)
    celda.font = Font(bold=True, size=11, color=COLOR_TITULO, name=FUENTE)

    for fila_titulo, titulo, cuerpo in secciones:
        celda = ws.cell(row=fila_titulo, column=2, value=titulo)
        celda.font = Font(bold=True, size=10, name=FUENTE)
        celda = ws.cell(row=fila_titulo + 1, column=2, value=cuerpo)
        celda.font = Font(size=10, name=FUENTE)
        celda.alignment = Alignment(wrap_text=True, vertical="top",
                                    horizontal="left")
        ws.merge_cells(
            start_row=fila_titulo + 1, start_column=2,
            end_row=fila_titulo + 2, end_column=13,
        )


def escribir_excel(hoja_total, hoja_pnfh, kpis, secciones,
                   texto_cumple, texto_cierre_pnfh):
    """Escribe el xlsx completo (3 hojas, mismo orden del original)."""
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Comparativo_Inversion_Total"
    escribir_hoja(
        ws1, TITULO_TOTAL, SUBTITULO_TOTAL, hoja_total, HOJA_TOTAL_COLUMNAS,
        ANCHOS_TOTAL, COLOR_ENCAB_TOTAL, FILA_TOTAL_INVERSION,
        {"B": "TOTAL NACIONAL", "P": texto_cumple},
    )
    ws2 = wb.create_sheet("Comparativo_PNFH")
    escribir_hoja(
        ws2, TITULO_PNFH, SUBTITULO_PNFH, hoja_pnfh, HOJA_PNFH_COLUMNAS,
        ANCHOS_PNFH, COLOR_ENCAB_PNFH, FILA_TOTAL_PNFH,
        {"B": "TOTAL NACIONAL PNFH", "M": texto_cierre_pnfh},
    )
    ws3 = wb.create_sheet("Resumen_Ejecutivo")
    escribir_resumen(ws3, kpis, secciones)
    RUTA_SALIDA.parent.mkdir(parents=True, exist_ok=True)
    wb.save(RUTA_SALIDA)


# ── Main ────────────────────────────────────────────────────────────────────

def main():
    print("=" * 78)
    print(" COMPARATIVO DE ASIGNACION 2027 VS EJECUCION REAL 2026 ")
    print("=" * 78)

    print(f"[Comparativo] Leyendo asignacion 2027: {RUTA_ASIGNACION}")
    asig = cargar_asignacion()
    print(f"[Comparativo] Leyendo reales 2026:     {RUTA_CONTROL} "
          f"(hoja '{HOJA_CONTROL}', columna PNFH)")
    pnfh_2026 = cargar_pnfh_2026()

    hoja_total = construir_comparativo_total(asig)
    hoja_pnfh = construir_comparativo_pnfh(asig, pnfh_2026)

    checks = verificar(asig, hoja_total, hoja_pnfh, pnfh_2026)
    print()
    for nombre, valor, ok in checks:
        print(f"  {'OK   ' if ok else 'FALLO'} {nombre}: {valor}")
    if not all(ok for _, _, ok in checks):
        raise ValueError(
            "La verificacion fallo (fail-closed): las fuentes no cierran las "
            "identidades del comparativo; no se escribe ningun archivo."
        )

    kpis, secciones, cifras = construir_resumen(asig, pnfh_2026)

    n_cumple = int(asig["Cumple_Piso"].sum())
    texto_cumple = (
        "100% CUMPLE" if n_cumple == len(asig)
        else f"{n_cumple}/{len(asig)} CUMPLE"
    )
    cierre_pnfh = abs(
        asig["PNFH_Total"].sum()
        - (asig["PNFH_Piso"] + asig["PNFH_Equidad"]
           + asig["PNFH_Fomento"]).sum()
    )
    texto_cierre_pnfh = (
        "Distribución 100% Cuadrada con Bolsa Cerrada"
        if cierre_pnfh <= TOLERANCIA_COP
        else "REVISAR: el PNFH no cierra contra Piso + Equidad + Fomento"
    )

    try:
        escribir_excel(hoja_total, hoja_pnfh, kpis, secciones,
                       texto_cumple, texto_cierre_pnfh)
    except PermissionError:
        raise RuntimeError(
            f"No se pudo escribir {RUTA_SALIDA} (archivo abierto en Excel). "
            f"Cierrelo y vuelva a ejecutar."
        )

    print(f"\n[OK] Comparativo escrito: {RUTA_SALIDA}")
    print(f"    'Comparativo_Inversion_Total': {len(hoja_total)} deptos + TOTAL")
    print(f"    'Comparativo_PNFH':            {len(hoja_pnfh)} deptos + TOTAL")
    print(f"    'Resumen_Ejecutivo':           {len(kpis)} KPIs, "
          f"{len(secciones)} factores")

    print("\n=== RESUMEN (cifras vigentes) ===")
    print(f"Total inversion real 2026: {money(cifras['bolsa_26'])}")
    print(f"Total asignado 2027:       {money(cifras['bolsa_27'])}")
    print(f"Variacion nacional:        {cifras['pct_bolsa']:+.2f}%")
    print(f"PNFH 2026:                 {money(cifras['pnfh_26'])}")
    print(f"PNFH 2027:                 {money(cifras['pnfh_27'])} "
          f"({cifras['pct_pnfh']:+.2f}%)")
    print(f"Fitosanitario 2027:        {money(cifras['fito'])}")
    print(f"Proyectos 2027:            {money(cifras['proyectos'])}")
    print(f"Otros/Alianzas 2027:       {money(cifras['otros'])}")
    print(f"Cumple piso legal:         {n_cumple}/{len(asig)}")

    print("\n" + "=" * 78)
    print(" COMPARATIVO COMPLETADO OK ")
    print("=" * 78)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
