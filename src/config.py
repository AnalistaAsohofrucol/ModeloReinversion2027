r"""Configuración central del pipeline de reinversión territorial 2027.

Define las rutas canónicas de archivos, hiperparámetros numéricos, semillas de
reproducibilidad, parámetros presupuestales y la cobertura departamental del modelo
para el Fondo Nacional de Fomento Hortifrutícola (FNFH).

Componentes principales:
- Rutas canónicas: Directorios base, insumos crudos (`data/`), datos procesados
  (`data/processed/`) y entregables de resultados (`data/results/`).
- Cascada presupuestal 2027: Bolsa neta total ($45.235.957.632), asignaciones
  fijas para fitosanitario ($8.188.388.813) y proyectos productivos
  ($3.303.135.666, modalidad única 'completos' — todos los proyectos de la hoja
  Proyectos_2027), dejando el remanente ($33.744.433.153) para el Plan Nacional
  de Fomento Hortifrutícola (PNFH).
- Reglas legales y de equidad: Piso legal obligatorio del 50% del recaudo
  (Ley 118 de 1994, Art. 8) calculado sobre la proyección de recaudo corregida
  en origen (variante C de Grandes Superficies), y ponderaciones del índice de
  equidad S1 (40% producción agrícola, 30% comercialización SIPSA y 30% fomento a
  orígenes con recaudo fugado).
- Cobertura departamental:
  - Los 26 departamentos del modelo (desde la Corrida 12; antes 27 con Guaviare):
    Antioquia (incluye Urabá), Arauca, Atlántico, Bolívar, Boyacá, Caldas, Caquetá,
    Casanare, Cauca, Cesar, Chocó, Córdoba, Cundinamarca (incluye Bogotá D.C.),
    Huila, La Guajira, Magdalena, Meta, Nariño, Norte de Santander, Putumayo,
    Quindío, Risaralda, Santander, Sucre, Tolima y Valle del Cauca.
  - Consolidaciones territoriales: Bogotá D.C. consolidado en Cundinamarca y
    Urabá en Antioquia para mantener coherencia histórica y productiva.
  - Exclusiones por falta de información continua: Guainía, Vichada, Amazonas
    y Vaupés.
  - Exclusión legal: San Andrés y Providencia (archipiélago con régimen aduanero
    y tributario especial, exento de recaudo de la cuota parafiscal).
- Parámetros de modelado y reproducibilidad: Semilla determinista fija
  (`RANDOM_STATE = 42`), fracción de prueba (`TEST_SIZE = 0.2`) y variable objetivo
  de auditoría (`Inv_Real_2026`).
- Validación numérica: Margen de tolerancia de máximo $1 peso por redondeo
  en validaciones de sumas y cuadres presupuestales.

Para consultar el soporte metodológico y matemático detallado, ver:
- `docs/documentacion_tecnica_modelo_reinversion.md`
- `docs/scripts/metodologia_variante_c_gs_sipsa.md`
- `docs/scripts/metodologia_indice_equidad.md`
"""

from pathlib import Path

# ── Project root ──────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).resolve().parent.parent

# ── Data directories ─────────────────────────────────────────────────────────
DATA_DIR = BASE_DIR / 'data'
PROCESSED_DIR = DATA_DIR / 'processed'
RESULTS_DIR = DATA_DIR / 'results'

# ── Source files ─────────────────────────────────────────────────────────────
SIPSA_PATH = DATA_DIR / 'Toneladas abastecidas por departamento de origen (2018–2026).csv'
DOMICILIO_PATH = DATA_DIR / 'RECAUDO_DOMICILIO_2021_2026.xlsx'
ORIGEN_PATH = DATA_DIR / 'RECAUDO_ORIGEN_2021_2026.xlsx'
RESUMEN_INVERSION_PATH = DATA_DIR / 'Resumen_Inversion_2017_2026.xlsx'
CONTROL_MODELO_PATH = DATA_DIR / 'Control_modelo_2026.xlsx'
CONTROL_MODELO_SHEET = 'Control_modelo'

# ── Parámetros 2027 (cascada de distribución) ─────────────────────────────────
# Fuente oficial de la cascada 2027: Fito fijo -> Proyectos fijos -> PNFH
# (piso legal + equidad + fomento) -> Otros/alianzas.
DATA_PARAMETROS_2027_PATH = DATA_DIR / 'Data_Parametros_2027.xlsx'

# Hoja base del piso legal (recaudo 2027 por departamento). Desde 2026-10-14
# el piso usa la hoja corregida 'Proyeccion_Recaudo_GS_C' — corrección GS
# domicilio->origen, variante C (origen atribuible + Bogotá-origen $2.836,1M
# redistribuido a los departamentos de origen según abastecimiento SIPSA del
# mercado de Bogotá, ventana 2024-2025, 4 fuentes; corrección cero-suma: el
# total del recaudo NO cambia) — por mandato de la minuta del contrato
# (Art 8 Ley 118/1994: piso sobre la región de ORIGEN). La hoja oficial
# 'Proyeccion_Recaudo' (domicilio puro) y la 'Proyeccion_Recaudo_GS_B'
# (variante B) se conservan intactas como base de auditoría y rollback
# (generada por scripts/aplicar_correccion_gs_c.py desde
# data/results/analisis_gs/gs_correccion_2027_GS_C.csv, Fase 3a
# scripts/analisis_gs_sipsa_2027.py).
# Rollback: apuntar de vuelta a 'Proyeccion_Recaudo_GS_B'.
# Corrida 12: hoja GS_C12 = GS_C sin Guaviare (su recaudo SIPSA repartido; paso GV).
# Corrida 13: hoja GS_C13 = GS_C12 + nuevo recaudador CEA (sede Atlántico, mango) trasladado
# al origen (paso CEA, scripts/incorporar_recaudador_cea.py). Rollback: 'Proyeccion_Recaudo_GS_C12'.
RECAUDO_2027_SHEET = 'Proyeccion_Recaudo_GS_C13'

# Totales de validación contra las hojas de cálculo (tolerancia máxima de $1 peso por redondeo).
# RECAUDO_2027_TOTAL cierra igual con la hoja oficial y con la corregida
# (la corrección GS es cero-suma).
RECAUDO_2027_TOTAL = 62_078_637_796        # Proyeccion_Recaudo == GS_B == GS_C (cero-suma)
# FITO_2027_TOTAL: desde la Corrida 6 se lee de ParamFunc2.xlsx (ver sección
# Bolsa 2027 más abajo). Corridas 1-5: $8.188.388.813 (hoja Fitosanitario_2027).

# Modalidad UNICA de proyectos productivos fijos 2027: completos (todos los
# proyectos de la hoja Proyectos_2027). La modalidad 'seleccionados'
# (Risaralda Industria + Cebolla, $400M) fue eliminada el 2026-11-03 por
# decision de depuracion: la corrida oficial usa la hoja completa (via
# scripts/run_pipeline.py --escenario, o el wrapper oficial
# scripts/run_pipeline_C7_proyectos_completos.py).
PROYECTOS_2027_TOTAL = 3_303_135_666            # todos los proyectos de la hoja Proyectos_2027

# Bolsa Otros/alianzas: la hoja Alianzas_2026 fue eliminada; esos recursos
# ahora se administran bajo Proyectos_2027. Todos los rubros fijos se
# descuentan antes del PNFH; la etapa 4 de la cascada queda en $0.
BOLSA_OTROS_ALIANZAS = 0
CHOCO_ALIANZAS_FIJO = 0                    # deprecado: alianzas absorbidas por Proyectos
ALIANZAS_2026_TOTAL = 0                    # hoja eliminada

# Fomento especial PNFH: la maquinaria vive en T5 (top-ups suaves sobre el
# remanente 3b, financiados pro-rata, nunca rompen el piso legal ni el total
# de la bolsa), pero hoy NO hay objetivos activos. El objetivo fijo de SUCRE
# fue eliminado el 2026-09-21 por decisión del usuario (sigue en evaluación:
# puede volver como objetivo); la regla porcentual de CHOCO se eliminó el
# mismo día. Todo departamento se asigna por piso legal + equidad.

# ── Bolsa 2027 ────────────────────────────────────────────────────────────────
# Valor Neto de inversión 2027 (A+B+C-D-E) leído de la hoja 'Param_Func'.
# Corrida 6 (2026-11-10): la fuente pasa a data/ParamFunc2.xlsx (parámetros
# actualizados: Superávit $5.611,7M, UT y SyC $5.476,7M) => $46.408.370.270.
# La hoja Param_Func de Data_Parametros_2027.xlsx se conserva intacta para
# trazabilidad (daba $45.235.957.632, corridas 1-5). Rollback: apuntar
# PARAM_FUNC_PATH a DATA_PARAMETROS_2027_PATH.
# Corrida 7 (2026-11-19): ParamFunc3.xlsx (Superávit $5.402,3M; UT y SyC $5.404,1M)
# => $46.271.503.489. ParamFunc2.xlsx (Corrida 6, $46.408.370.270) queda intacto.
# Corrida 8 (2026-11-30): ParamFunc_5.xlsx => $47.381.380.544 (sin hoja Hoja2: el
# Fitosanitario se toma de data/Proyectos_formulados_2027.xlsx). ParamFunc3.xlsx
# (Corrida 7, $46.271.503.489) queda intacto.
# Corrida 11 (2026-12-10): ParamFunc_6.xlsx (gastos de funcionamiento $4.859,8M, otros
# ingresos $1.882,3M, superávit $5.994,4M) y RESERVA (F) de $1.000M que se resta al final y
# no se reinvierte => $47.331.142.426. ParamFunc_5.xlsx (Corridas 8-10) queda intacto.
PARAM_FUNC_PATH = DATA_DIR / 'ParamFunc_6.xlsx'
# Tabla de proyectos formulados (E8). También es la fuente del total Fitosanitario
# cuando el libro de parámetros no trae la hoja de detalle.
# Corrida 11: copia _C11 con la distribución del Plan Nacional suavizada (Tolima, Córdoba y
# Huila ceden el doble que los otros 14 departamentos con sobreinversión, a favor de
# Cundinamarca). El archivo original (Corridas 8-10) queda intacto.
PROYECTOS_FORMULADOS_PATH = DATA_DIR / 'Proyectos_formulados_2027_C11.xlsx'
# Corrida 11: reparto del Fitosanitario por departamento con los porcentajes nuevos (incluye
# Cundinamarca). La hoja Fitosanitario_2027 de Data_Parametros (Corridas 6-10) queda intacta.
# None = usar esa hoja.
# Corrida 13: valores nuevos por departamento (11-dic-2026), mismo total $8.248.079.101.
FITO_DISTRIBUCION_PATH = DATA_DIR / 'Fitosanitario_2027_C13.xlsx'
PARAM_FUNC_SHEET = 'Param_Func'


def leer_excel_seguro(ruta, **kwargs):
    """pd.read_excel que funciona aunque el libro esté abierto en Excel.

    Si Windows bloquea el archivo (PermissionError), lo copia a un temporal y
    lee la copia. El archivo original nunca se modifica.
    """
    import shutil as _sh
    import tempfile as _tf
    import pandas as _pd
    try:
        return _pd.read_excel(ruta, **kwargs)
    except PermissionError:
        with _tf.TemporaryDirectory() as tmp:
            copia = Path(tmp) / Path(ruta).name
            _sh.copy2(ruta, copia)
            return _pd.read_excel(copia, **kwargs)


def _leer_bolsa_2027() -> int:
    """Lee 'Valor neto de inversión 2027' de la hoja Param_Func (redondeado a pesos)."""
    import pandas as _pd
    hoja = leer_excel_seguro(PARAM_FUNC_PATH, sheet_name=PARAM_FUNC_SHEET, header=None)
    for _, fila in hoja.iterrows():
        for j, celda in enumerate(fila):
            if isinstance(celda, str) and celda.strip().lower().startswith('valor neto de inversi'):
                valor = _pd.to_numeric(fila.iloc[j + 1], errors='coerce')
                if _pd.notna(valor) and valor > 0:
                    return int(round(float(valor)))
    raise ValueError(f"No se encontró 'Valor neto de inversión 2027' en {PARAM_FUNC_PATH.name}/{PARAM_FUNC_SHEET}")


BOLSA_2027 = _leer_bolsa_2027()


def _leer_reserva_2027() -> int:
    """Reserva (F) de Param_Func: se resta al final del valor neto y no se reinvierte (0 si no existe)."""
    import pandas as _pd
    hoja = leer_excel_seguro(PARAM_FUNC_PATH, sheet_name=PARAM_FUNC_SHEET, header=None)
    for _, fila in hoja.iterrows():
        for j, celda in enumerate(fila):
            if isinstance(celda, str) and celda.strip().upper().startswith('(F)'):
                valor = _pd.to_numeric(fila.iloc[j + 1], errors='coerce')
                if _pd.notna(valor):
                    return int(round(float(valor)))
    return 0


# Corrida 11: reserva de $1.000M (ya descontada en BOLSA_2027; se informa aparte).
RESERVA_2027 = _leer_reserva_2027()


def _leer_fito_2027() -> int:
    """Total Fitosanitario 2027: hoja de detalle del libro de parámetros (AÑO 2027) o,
    si ese libro no la trae, la fila 'Fitosanitario' de la tabla de proyectos formulados."""
    import pandas as _pd
    try:
        hoja = leer_excel_seguro(PARAM_FUNC_PATH, sheet_name=PARAM_FUNC_DETALLE_SHEET, header=None)
    except ValueError:  # el libro no tiene la hoja de detalle
        pf = leer_excel_seguro(PROYECTOS_FORMULADOS_PATH, sheet_name="Proyectos_2027")
        fila = pf[pf["Columna en la tabla"].astype(str).str.strip().str.lower() == "fitosanitario"]
        if fila.empty:
            raise ValueError(f"Sin total Fitosanitario: {PARAM_FUNC_PATH.name} no tiene {PARAM_FUNC_DETALLE_SHEET} "
                             f"y {PROYECTOS_FORMULADOS_PATH.name} no tiene la fila Fitosanitario")
        return int(round(float(fila["Valor 2027"].sum())))
    col_2027 = None
    for _, fila in hoja.iterrows():
        for j, celda in enumerate(fila):
            if isinstance(celda, str) and celda.strip().upper() == 'AÑO 2027':
                col_2027 = j
        if col_2027 is not None:
            break
    for _, fila in hoja.iterrows():
        textos = [str(c).strip().lower() for c in fila if isinstance(c, str)]
        if 'fitosanitario' in textos and col_2027 is not None:
            valor = _pd.to_numeric(fila.iloc[col_2027], errors='coerce')
            if _pd.notna(valor) and valor > 0:
                return int(round(float(valor)))
    raise ValueError(f"No se encontró 'Fitosanitario' AÑO 2027 en {PARAM_FUNC_PATH.name}/{PARAM_FUNC_DETALLE_SHEET}")


# Corrida 6: Fitosanitario 2027 = $8.248.984.257 (ParamFunc2.xlsx, Hoja2). La hoja
# Fitosanitario_2027 de Data_Parametros (19 deptos, $8.188.388.813) se conserva
# intacta y su reparto se ESCALA proporcionalmente a este total (decisión del
# usuario 2026-11-10; src/parametros_2027.cargar_fitosanitario_2027).
# Proyectos 2027 NO cambian (se mantiene la hoja Proyectos_2027, $3.303.135.666).
PARAM_FUNC_DETALLE_SHEET = 'Hoja2'
FITO_2027_TOTAL = _leer_fito_2027()

# Remanente PNFH = bolsa - rubros fijos (antes escrito a mano: $33.744.433.153).
PNFH_REMANENTE_2027 = BOLSA_2027 - FITO_2027_TOTAL - PROYECTOS_2027_TOTAL - BOLSA_OTROS_ALIANZAS

# ── Restricciones legales de la cascada ───────────────────────────────────────
PISO_FRACCION = 0.50   # piso legal: 50% del recaudo 2027 (Ley 118/1994, Art. 8)
# CAP anti-explosión ELIMINADO (decisión 2026-09-19: el piso legal es
# inviolable y prima sobre cualquier CAP). Se conserva el parámetro para una
# eventual reactivación futura; None = sin CAP.
CAP_FRACCION = None

# ── Outputs ───────────────────────────────────────────────────────────────────
VALIDACION_MODELO_PATH = RESULTS_DIR / '07_validacion_modelo.xlsx'

# ── Projections 2027 ────────────────────────────────────────────────────────
#   Fuente principal: Holt-Winters desde Area_Produccion_2019-2027.xlsx
AREA_PROD_HW_PATH = DATA_DIR / 'Area_Produccion_2019-2027.xlsx'

# ── Domicilio 2027 projection (pre-projected) ──────────────────────────────
# Base del lado ML (features del dataset + equidad). Desde 2026-10-14 usa la
# corrección GS variante C: el Bogotá-origen ($2.836,1M) que la variante B
# había dejado en la fila BOGOTA D.C. del archivo GS_B (consolidada en
# CUNDINAMARCA por build_ml_dataset antes de calcular sF) se redistribuye a
# los orígenes reales según los shares SIPSA del mercado de Bogotá (ventana
# 2024-2025, Fase 3a; renormalizado por CHOCO/GUAVIARE, destinos sin fila ML).
# Corrección cero-suma: el total del archivo NO cambia. Mismo tratamiento que
# el piso legal (hoja 'Proyeccion_Recaudo_GS_C', Fase 3b). Generada por
# scripts/aplicar_correccion_gs_ml_c.py desde el archivo GS_B (Fase 2b). El
# original 'Proyeccion_recaudo_domicilio_2027.xlsx' y el GS_B se conservan
# intactos como base de auditoría y rollback.
# Rollback: apuntar de vuelta a 'Proyeccion_recaudo_domicilio_GS_B_2027.xlsx'.
# Corrida 6 (2026-11-10): el domicilio ML sale de la MISMA hoja oficial del piso
# (RECAUDO_2027_SHEET) y cuadra con $62.078.637.796. Lo genera
# scripts/generar_domicilio_oficial.py (paso DOM). El archivo anterior
# 'Proyeccion_recaudo_domicilio_GS_C_2027.xlsx' ($65.822M) queda intacto.
# Rollback: apuntar de vuelta a ese archivo.
PROYECCION_DOMICILIO_PATH = DATA_DIR / 'Proyeccion_recaudo_domicilio_GS_C_2027_oficial.xlsx'

# ── Origen 2027 projection (generated by scripts/proyectar_origen_2027.py) ──
PROYECCION_ORIGEN_DIR = BASE_DIR / 'results' / 'proyeccion_origen_2027'
PROYECCION_ORIGEN_FRUTAS_PATH = PROYECCION_ORIGEN_DIR / 'proyeccion_origen_frutas.csv'
PROYECCION_ORIGEN_HORTALIZAS_PATH = PROYECCION_ORIGEN_DIR / 'proyeccion_origen_hortalizas.csv'
PROYECCION_ORIGEN_PATH = PROYECCION_ORIGEN_DIR / 'proyeccion_origen_total.csv'

# ── Model constants ───────────────────────────────────────────────────────────
RANDOM_STATE = 42
TEST_SIZE = 0.2

# ML training/evaluation target: REAL 2026 investment per department (audit).
# The index (Target_Inversion) is the JUDGE for the mechanical allocation; the
# ML models act as AUDITOR, explaining the Fondo's real past investment with the
# index factors. Training ML against Target_Inversion was circular (closed
# function of the features -> LOOCV R²=1.0), so the ML target is now the real
# investment (Inv_Real_2026), producing honest metrics.
TARGET_COL = 'Inv_Real_2026'

# Mechanical allocation target (piso 50% + equity index S1). Kept as a column
# and in the 05/06 allocation outputs, but never used to train the ML models.
MECHANICAL_TARGET_COL = 'Target_Inversion'

# ── Equity index weights (3-component, Escenario S1) ──────────────────────
#   Indice_Equidad_d = w_Prod · sP_d + w_SIPSA · sS_d + w_Fomento · sF_d
#
#   Donde:
#     sP_d = Produccion_EVAS_d / Σ Produccion_EVAS    (share productivo)
#     sS_d = Volumen_SIPSA_Total_d / Σ SIPSA_Total    (share comercial)
#     sF_d = max(0, Recaudo_Origen_d - Recaudo_Domicilio_d) / Σ max(0, ...)
#                                                  (share de fomento — fuga negativa)
#     w_Prod = 0.40, w_SIPSA = 0.30, w_Fomento = 0.30
#
#   Contexto de política (ACTUALIZADO 2026-09-30 — ver
#   docs/historicos/escenarios_indice_equidad.md sección 12):
#     El piso mínimo del 50% (Ley 118/1994, Art. 8) se calcula ahora sobre el
#     recaudo CORREGIDO GS (hoja Proyeccion_Recaudo_GS_C, variante C) por
#     mandato de la minuta del contrato ("región de origen"). Esto SUPERSEDE
#     la práctica del 2026-08-11 (piso sobre recaudo domiciliado puro, tal
#     como operaba el Fondo). El componente de Fomento sF sigue corrigiendo
#     DENTRO del índice la distorsión residencial NO-GS (recaudo sin
#     atribución de origen). Corregido (Fase 3c, 2026-10-14): el lado
#     domicilio del dataset ML usa ahora la misma variante C que el piso
#     (PROYECCION_DOMICILIO_PATH → archivo GS_C ML), de modo que sF opera
#     sobre el domicilio corregido y se evita la doble corrección GS.
#
#   Justificación (Escenario S1):
#     1. El índice 2-comp (50/50) correlaciona 0.721 con el recaudo domiciliado
#        → contaminado por el sesgo de sede fiscal.
#     2. S1 corta esa correlación a 0.453 y mantiene alineación razonable con
#        la inversión real 2026 (0.719). Mueve 24.4% de la bolsa de equidad.
#     3. sF solo da peso a departamentos con fuga negativa (Origen > Domicilio):
#        16 de 27 (Tolima, Huila, Quindío, Chocó, Nariño, Cauca, ...).
WEIGHT_PRODUCTION = 0.40
WEIGHT_SIPSA = 0.30
WEIGHT_FOMENTO = 0.30
LEGAL_SPLIT_RATIO = 0.5

# ── Departamentos excluidos ───────────────────────────────────────────────────
# Departamentos del sur-oriente sin información continua en las fuentes oficiales
EXCLUDED_SUR_ORIENTE = ['GUAINIA', 'VICHADA', 'AMAZONAS', 'VAUPES']
# Archipiélago con régimen aduanero y tributario especial, sin recaudo de cuota parafiscal hortifrutícola
EXCLUDED_ISLAS = ['SAN ANDRES']
# Corrida 12 (11-dic-2026): departamentos sin recaudo por domicilio y sin inversión
# programada para 2027. Su recaudo GS_C (solo atribuido por SIPSA) se reparte entre
# los demás departamentos de origen (scripts/excluir_recaudo_sin_alcance.py, paso GV).
EXCLUDED_SIN_RECAUDO = ['GUAVIARE']
# Número de departamentos del modelo (27 hasta la Corrida 11; 26 sin Guaviare).
N_DEPTOS_MODELO = 26
