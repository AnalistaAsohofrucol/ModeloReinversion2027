"""Genera los entregables oficiales del modelo de reinversion (Tarea T6).

Este script consolida los resultados del pipeline nuevo (T1 a T5) y produce
los entregables oficiales de asignacion presupuestal y validacion del modelo
para los 27 departamentos del modelo:

Insumos del pipeline:
    - T1: data/processed/dataset_share.csv (target_share y caracteristicas)
    - T2: data/results/evidencia/t2_loocv_ridge_por_depto.csv (modelo Ridge)
    - T3: data/results/evidencia/t3_loocv_rf_por_depto.csv (modelo Random Forest)
    - T5: data/results/evidencia/t5_asignacion_final_modelo.csv (cascada presupuestal)

Entregables generados:
    - data/results/05_asignacion_final.csv: Tabla plana completa con todas las
      columnas tecnicas y trazabilidad presupuestal (piso legal, equidad, fomento).
    - data/results/05_asignacion_final.xlsx: Archivo Excel con 2 hojas:
        * 'Produccion_SIPSA': Produccion agricola y volumenes SIPSA por departamento.
        * 'Asignacion_2027': Resumen ejecutivo de asignacion segun minuta contractual.
    - data/results/07_validacion_modelo.xlsx: Hojas 'Por Departamento' y 'Por Region'
      con metricas de contraste y error frente a la inversion historica.
    - data/results/07_validacion_modelo.csv: Copia plana de la validacion departamental.
    - data/results/evidencia/t6_antes_vs_despues.csv: Evidencia comparativa del cambio.

Para mas detalles metodologicos, consulte docs/proceso_completo_pipeline.md y
docs/documentacion_tecnica_modelo_reinversion.md.

Uso:
    python scripts/generar_entregable_final.py
"""

import sys
from pathlib import Path
import unicodedata

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / 'src'))
from config import (DATA_DIR, RESULTS_DIR, PROCESSED_DIR,
                    CONTROL_MODELO_PATH,
                    BOLSA_2027)
from io_utils import safe_excel_writer


EVIDENCIA_DIR = RESULTS_DIR / 'evidencia'

# Proyeccion de recaudo origen por grupos de frutas y hortalizas (generada por
# scripts/proyectar_origen_2027.py). Se usa para repartir la asignacion final
# por rubro segun la minuta contractual.
ORIGEN_2027_DIR = Path(__file__).resolve().parent.parent / 'results' / 'proyeccion_origen_2027'
ORIGEN_FRUTAS_PATH = ORIGEN_2027_DIR / 'proyeccion_origen_frutas.csv'
ORIGEN_HORTALIZAS_PATH = ORIGEN_2027_DIR / 'proyeccion_origen_hortalizas.csv'

# Orden canonico de regiones usado para ordenar las filas de la hoja 'Por Region'.
ORDEN_REGIONES = ['CARIBE', 'PACIFICA', 'EJE CAFETERO Y ANTIOQUIA',
                  'CENTRAL', 'LLANOS / ORINOQUIA', 'AMAZONIA']

# Columnas del CSV 05: tabla plana completa con trazabilidad presupuestal
# (piso legal, equidad y fomento) para los consumidores del pipeline.
COLS_CSV = [
    'Departamento',
    'Produccion_Frutas', 'Produccion_Hortalizas',
    'Peso_Frutas', 'Peso_Hortalizas',
    'Recaudo_Domicilio', 'Recaudo_Origen_Antes',
    'Recaudo_Origen_Frutas_2027', 'Recaudo_Origen_Hortalizas_2027',
    'Peso_Frutas_Origen', 'Peso_Hortalizas_Origen',
    'Fuga_Neta', 'Recaudo_2027',
    'Target_Inversion', 'Inv_Real_2026',
    'share_real', 'share_productores', 'target_share',
    'Asignacion_Ridge', 'Asignacion_RF', 'Asignacion_Modelo_Promedio',
    'Monto_Final', 'Share_Final', 'Cumple_Piso', 'Toca_CAP',
    'Piso_Legal_50', 'Total_Recibido',
    'Monto_Final_Frutas', 'Monto_Final_Hortalizas',
    'Total_Recibido_Frutas', 'Total_Recibido_Hortalizas',
    'Fito_Asignado', 'Proyectos_Asignado',
    'PNFH_Piso', 'PNFH_Equidad', 'PNFH_Fomento', 'PNFH_Total',
    'Otros_Alianzas',
    'PNFH', 'Fitosanitario', 'Proyectos', 'Otros',
]

# Hojas del archivo Excel 05 (entregable ejecutivo de 2 hojas). La hoja de
# asignacion reporta 'PNFH' (= PNFH_Total) sin el desglose Piso/Equidad/Fomento.
COLS_HOJA_SIPSA = [
    'Departamento', 'Produccion_Frutas', 'Produccion_Hortalizas',
    'Volumen_SIPSA_Total', 'SIPSA_Frutas', 'SIPSA_Hortalizas',
    'Peso_Frutas', 'Peso_Hortalizas',
]
COLS_HOJA_ASIGNACION = [
    'Departamento', 'Region',
    'Inversion minima legal 50%', 'Excedente PNFH', 'Fomento especial',
    'Proyeccion de inversion territorial 2027',
    'PNFH', 'Proyectos', 'Fitosanitario',
    # «Posible inversión»: la división frutas/hortalizas es orientativa (share por
    # recaudo en origen), no mandatoria.
    'Inversion Total', 'Posible inversión en frutas', 'Posible inversión en hortalizas',
]


def construir_hoja_asignacion(asignacion, regiones):
    """Construye la hoja de asignacion 2027 formateada para el reporte ejecutivo en Excel.

    Estructura las columnas segun la minuta del contrato y el Art. 8 de la Ley 118 de 1994:
      - 'Inversion minima legal 50%': Garantia legal minima sobre el recaudo regional.
      - 'Excedente PNFH': Recursos distribuidos por el indice de equidad territorial.
      - 'Fomento especial': Apoyos presupuestales extraordinarios a departamentos priorizados.
      - 'Proyeccion de inversion territorial 2027': Suma del piso legal y los componentes PNFH.
      - Rubros fijos ('PNFH', 'Proyectos', 'Fitosanitario') e inversion total por grupos de frutas y hortalizas.

    Args:
        asignacion (pd.DataFrame): Asignacion presupuestal calculada para los 27 departamentos del modelo.
        regiones (pd.DataFrame): Mapeo de departamento a region geografica.

    Returns:
        pd.DataFrame: Tabla ordenada por departamento con una fila final de totales nacionales.
    """
    df = asignacion[['Departamento']].copy()
    df['Depto_Key'] = df['Departamento'].apply(strip_accents).str.upper().str.strip()
    df = df.merge(regiones[['Depto_Key', 'Region']], on='Depto_Key', how='left')

    df['Inversion minima legal 50%'] = asignacion['Piso_Legal_50']
    df['Excedente PNFH'] = asignacion['PNFH_Equidad']
    df['Fomento especial'] = asignacion['PNFH_Fomento']
    df['Proyeccion de inversion territorial 2027'] = (
        asignacion['Piso_Legal_50']
        + asignacion['PNFH_Equidad']
        + asignacion['PNFH_Fomento']
    )
    df['PNFH'] = asignacion['PNFH_Total']
    df['Proyectos'] = asignacion['Proyectos_Asignado']
    df['Fitosanitario'] = asignacion['Fito_Asignado']
    df['Inversion Total'] = asignacion['Total_Recibido']
    df['Posible inversión en frutas'] = asignacion['Total_Recibido_Frutas']
    df['Posible inversión en hortalizas'] = asignacion['Total_Recibido_Hortalizas']

    df = df[COLS_HOJA_ASIGNACION].copy()
    df = df.sort_values('Departamento').reset_index(drop=True)

    total_row = {'Departamento': 'TOTAL NACIONAL'}
    for col in COLS_HOJA_ASIGNACION:
        if col not in ('Departamento', 'Region'):
            total_row[col] = df[col].sum()
    df = pd.concat([df, pd.DataFrame([total_row])], ignore_index=True)
    return df


def strip_accents(s):
    """Elimina acentos y tildes de una cadena de texto para cruces de datos confiables.

    Args:
        s (str | Any): Texto a normalizar. Si no es un string, se retorna sin cambios.

    Returns:
        str | Any: Cadena sin tildes ni marcas diacriticas.
    """
    if not isinstance(s, str):
        return s
    nfkd = unicodedata.normalize('NFKD', s)
    return ''.join(c for c in nfkd if not unicodedata.category(c).startswith('M'))


def leer_archivo_viejo():
    """Lee la asignacion previa en disco antes de generar los nuevos entregables.

    Permite comparar los valores anteriores con los nuevos resultados en la evidencia T6.
    Si el archivo no existe o no tiene la columna de asignacion, devuelve None.

    Args:
        Ninguno.

    Returns:
        pd.DataFrame | None: Tabla con 'Departamento' y el valor anterior, o None si no existe.
    """
    ruta = RESULTS_DIR / '05_asignacion_final.csv'
    if not ruta.exists():
        return None
    df = pd.read_csv(ruta)
    cols = list(df.columns)
    if 'Asignacion_Final_Stacking' in cols:
        return df[['Departamento', 'Asignacion_Final_Stacking']].copy()
    if 'Target_Inversion' in cols:
        return df[['Departamento', 'Target_Inversion']].copy()
    return None


def cargar_datos():
    """Carga los archivos de resultados intermedios de las tareas T1, T2, T3 y T5.

    Normaliza los nombres de departamento en cada DataFrame mediante una clave
    en mayusculas y sin acentos para realizar cruces consistentes.

    Args:
        Ninguno.

    Returns:
        tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
            - share: Dataset procesado con caracteristicas y target (T1).
            - t2: Predicciones del modelo Ridge (T2).
            - t3: Predicciones del modelo Random Forest (T3).
            - t5: Asignacion final de la cascada presupuestal con reglas de negocio (T5).
    """
    share = pd.read_csv(PROCESSED_DIR / 'dataset_share.csv')
    t2 = pd.read_csv(EVIDENCIA_DIR / 't2_loocv_ridge_por_depto.csv')
    t3 = pd.read_csv(EVIDENCIA_DIR / 't3_loocv_rf_por_depto.csv')
    t5 = pd.read_csv(EVIDENCIA_DIR / 't5_asignacion_final_modelo.csv')

    share['Depto_Key'] = share['Departamento'].apply(strip_accents).str.upper().str.strip()
    t2['Depto_Key'] = t2['Departamento'].apply(strip_accents).str.upper().str.strip()
    t3['Depto_Key'] = t3['Departamento'].apply(strip_accents).str.upper().str.strip()
    t5['Depto_Key'] = t5['Departamento'].apply(strip_accents).str.upper().str.strip()

    return share, t2, t3, t5


def cargar_regiones():
    """Carga el mapa de regiones por departamento desde el archivo de control.

    Args:
        Ninguno.

    Returns:
        pd.DataFrame: Tabla con columnas 'Depto_Key' y 'Region' para los 27 departamentos del modelo,
            excluyendo filas de totales.
    """
    ctrl = pd.read_excel(CONTROL_MODELO_PATH, sheet_name='Control_modelo')
    ctrl = ctrl[ctrl['Departamento'].astype(str).str.strip().str.lower() != 'total'].copy()
    ctrl_cols = {list(ctrl.columns)[1]: 'Region'}
    ctrl = ctrl.rename(columns=ctrl_cols)
    ctrl = ctrl[['Departamento', 'Region']].copy()
    ctrl['Depto_Key'] = ctrl['Departamento'].apply(strip_accents).str.upper().str.strip()
    return ctrl[['Depto_Key', 'Region']]


def cargar_recaudo_origen_segmentado():
    """Carga la proyeccion 2027 de recaudo en origen para frutas y hortalizas.

    Lee los archivos generados por `scripts/proyectar_origen_2027.py` para distribuir
    la asignacion presupuestal final segun la proporcion de recaudo de cada grupo.

    Args:
        Ninguno.

    Returns:
        pd.DataFrame: Tabla con 'Depto_Key' y los recaudos proyectados por grupos de frutas y hortalizas.
    """
    frutas = pd.read_csv(ORIGEN_FRUTAS_PATH)
    hortalizas = pd.read_csv(ORIGEN_HORTALIZAS_PATH)
    df = frutas[['Departamento', 'Recaudo_Origen_Frutas_2027']].merge(
        hortalizas[['Departamento', 'Recaudo_Origen_Hortalizas_2027']],
        on='Departamento', how='outer')
    df['Depto_Key'] = df['Departamento'].apply(strip_accents).str.upper().str.strip()
    return df[['Depto_Key', 'Recaudo_Origen_Frutas_2027', 'Recaudo_Origen_Hortalizas_2027']]


def construir_asignacion(share, t2, t3, t5):
    """Construye la tabla consolidada de asignacion final para los 27 departamentos del modelo.

    Integra las participaciones de los modelos Ridge y Random Forest, escala sus montos
    a la bolsa 2027, desagrega por grupos de frutas y hortalizas segun el recaudo de origen,
    y distribuye los rubros presupuestales (Fitosanitario, Proyectos, PNFH y Otros).

    Args:
        share (pd.DataFrame): Dataset base con variables productivas y de recaudo (T1).
        t2 (pd.DataFrame): Resultados de validacion cruzada del modelo Ridge (T2).
        t3 (pd.DataFrame): Resultados de validacion cruzada del modelo Random Forest (T3).
        t5 (pd.DataFrame): Resultados de la cascada de asignacion final con reglas de negocio (T5).

    Returns:
        tuple[pd.DataFrame, float]:
            - DataFrame con todas las columnas de entrega ordenado alfabeticamente por departamento.
            - Monto total de la bolsa 2027 en pesos colombianos.
    """
    bolsa_total = BOLSA_2027

    base = share[
        ['Depto_Key', 'Departamento',
         'Produccion_Frutas', 'Produccion_Hortalizas',
         'Volumen_SIPSA_Total', 'SIPSA_Frutas', 'SIPSA_Hortalizas',
         'Recaudo_Domicilio', 'Recaudo_Origen_Antes', 'Fuga_Neta',
         'Target_Inversion', 'Inv_Real_2026',
         'share_real', 'share_productores', 'target_share']
    ].copy()

    # Agregar recaudo origen segmentado (Frutas/Hortalizas) para repartir la
    # asignacion final por rubro segun la minuta (basado en recaudo origen).
    origen_seg = cargar_recaudo_origen_segmentado()
    base = base.merge(origen_seg, on='Depto_Key', how='left')

    # Target_Inversion del dataset es el recaudo bruto proyectado (~$65.7B).
    # En el entregable (CSV y XLSX) se reporta el target con parametros de
    # funcionamiento aplicados (escala bolsa neta 2027): reescalado
    # proporcional para sumar exactamente BOLSA_2027. dataset_share.csv NO se
    # modifica: el ML usa el valor crudo como feature.
    base['Target_Inversion'] = (
        base['Target_Inversion'] * (bolsa_total / base['Target_Inversion'].sum())
    )

    base['Peso_Frutas'] = np.where(
        base['Produccion_Frutas'] + base['Produccion_Hortalizas'] > 0,
        base['Produccion_Frutas'] / (base['Produccion_Frutas'] + base['Produccion_Hortalizas']),
        0.5)
    base['Peso_Hortalizas'] = 1.0 - base['Peso_Frutas']

    base = base.merge(
        t2[['Depto_Key', 'share_predicha_reescalada']].rename(
            columns={'share_predicha_reescalada': 'share_ridge'}),
        on='Depto_Key', how='left')
    base = base.merge(
        t3[['Depto_Key', 'share_predicha_reescalada']].rename(
            columns={'share_predicha_reescalada': 'share_rf'}),
        on='Depto_Key', how='left')
    base = base.merge(
        t5[['Depto_Key', 'Monto_Modelo_Bruto', 'Monto_Final',
            'Share_Final', 'Cumple_Piso', 'Toca_CAP',
            'Recaudo_2027', 'Piso_Legal_50', 'Total_Recibido',
            'Fito_Asignado', 'Proyectos_Asignado',
            'PNFH_Piso', 'PNFH_Equidad', 'PNFH_Fomento', 'PNFH_Total',
            'Otros_Alianzas']],
        on='Depto_Key', how='left')

    base['Asignacion_Ridge'] = base['share_ridge'] * bolsa_total
    base['Asignacion_RF'] = base['share_rf'] * bolsa_total
    base['Asignacion_Modelo_Promedio'] = base['Monto_Modelo_Bruto']

    # ── Desagregacion por rubro: Frutas / Hortalizas (recaudo origen) ───────
    # La minuta define que la segmentacion se base en el recaudo origen, no en
    # la produccion. Se proyecta a 2027 desde scripts/proyectar_origen_2027.py.
    origen_total = base['Recaudo_Origen_Frutas_2027'] + base['Recaudo_Origen_Hortalizas_2027']
    base['Peso_Frutas_Origen'] = np.where(
        origen_total > 0,
        base['Recaudo_Origen_Frutas_2027'] / origen_total,
        0.5)
    base['Peso_Hortalizas_Origen'] = 1.0 - base['Peso_Frutas_Origen']

    base['Monto_Final_Frutas'] = base['Monto_Final'] * base['Peso_Frutas_Origen']
    base['Monto_Final_Hortalizas'] = base['Monto_Final'] * base['Peso_Hortalizas_Origen']
    base['Total_Recibido_Frutas'] = base['Total_Recibido'] * base['Peso_Frutas_Origen']
    base['Total_Recibido_Hortalizas'] = base['Total_Recibido'] * base['Peso_Hortalizas_Origen']

    # ── Desagregacion Fitosanitario / Proyectos / PNFH / Otros ──────────────
    # Se toma directamente de las etapas de la cascada (T5). Identidades:
    #   Monto_Final    = Fitosanitario + Proyectos + PNFH
    #   Total_Recibido = Monto_Final + Otros
    base['Fitosanitario'] = base['Fito_Asignado']
    base['Proyectos'] = base['Proyectos_Asignado']
    base['PNFH'] = base['PNFH_Total']
    base['Otros'] = base['Otros_Alianzas']

    # El CSV conserva exactamente COLS_CSV (tabla plana, sin cambios). Las 3
    # columnas SIPSA viajan en el DataFrame interno para la hoja
    # 'Produccion_SIPSA' del XLSX (no van al CSV).
    cols_sipsa = ['Volumen_SIPSA_Total', 'SIPSA_Frutas', 'SIPSA_Hortalizas']
    out = base[COLS_CSV[:3] + cols_sipsa + COLS_CSV[3:]].copy()
    out = out.sort_values('Departamento').reset_index(drop=True)
    return out, bolsa_total


def construir_validacion(asignacion, regiones, bolsa_total):
    """Construye la tabla de validacion por departamento para el entregable 07.

    Calcula la inversion historica 2026 escalada a la bolsa 2027 como base de comparacion,
    y computa los porcentajes de error del modelo promedio y de la asignacion final.

    Args:
        asignacion (pd.DataFrame): Tabla de asignacion final generada por `construir_asignacion`.
        regiones (pd.DataFrame): Mapeo de departamento a region.
        bolsa_total (float): Monto total de la bolsa 2027 en pesos colombianos.

    Returns:
        pd.DataFrame: Tabla departamental con montos historicos escalados, montos asignados
            y errores relativos porcentuales.
    """
    df = asignacion.copy()
    df['Depto_Key'] = df['Departamento'].apply(strip_accents).str.upper().str.strip()
    df = df.merge(regiones, on='Depto_Key', how='left')

    df['Monto_Modelo_Promedio'] = df['Asignacion_Modelo_Promedio']
    df['Inv_Real_2026_Escalado'] = df['share_real'] * bolsa_total
    df['Error_Modelo_Promedio'] = np.where(
        df['Inv_Real_2026_Escalado'] != 0,
        (df['Monto_Modelo_Promedio'] - df['Inv_Real_2026_Escalado'])
        / df['Inv_Real_2026_Escalado'],
        np.nan)
    df['Error_Final'] = np.where(
        df['Inv_Real_2026_Escalado'] != 0,
        (df['Monto_Final'] - df['Inv_Real_2026_Escalado'])
        / df['Inv_Real_2026_Escalado'],
        np.nan)

    cols = ['Departamento', 'Region', 'Inv_Real_2026', 'Inv_Real_2026_Escalado',
            'Monto_Modelo_Promedio', 'Monto_Final',
            'Error_Modelo_Promedio', 'Error_Final',
            'PNFH', 'Fitosanitario', 'Proyectos', 'Otros']
    out = df[cols].copy()
    out = out.sort_values('Departamento').reset_index(drop=True)
    return out


def construir_validacion_region(validacion):
    """Agrega las metricas de validacion por region geografica y total nacional.

    Agrupa la inversion historica y las asignaciones del modelo a nivel de region,
    calcula los errores relativos regionales y anade una fila con el total consolidado.

    Args:
        validacion (pd.DataFrame): Tabla de validacion departamental generada por `construir_validacion`.

    Returns:
        pd.DataFrame: Resumen por region ordenado canonicamente, incluyendo la fila 'TOTAL NACIONAL'.
    """
    df = validacion.copy()

    regiones = df.groupby('Region').agg(
        Inv_Real_2026=('Inv_Real_2026', 'sum'),
        Inv_Real_2026_Escalado=('Inv_Real_2026_Escalado', 'sum'),
        Monto_Modelo_Promedio=('Monto_Modelo_Promedio', 'sum'),
        Monto_Final=('Monto_Final', 'sum'),
        PNFH=('PNFH', 'sum'),
        Fitosanitario=('Fitosanitario', 'sum'),
        Proyectos=('Proyectos', 'sum'),
        Otros=('Otros', 'sum'),
        Departamentos=('Departamento', lambda x: ', '.join(sorted(x))),
    ).reset_index()

    regiones['Error_Modelo_Promedio'] = np.where(
        regiones['Inv_Real_2026_Escalado'] != 0,
        (regiones['Monto_Modelo_Promedio'] - regiones['Inv_Real_2026_Escalado'])
        / regiones['Inv_Real_2026_Escalado'],
        np.nan)
    regiones['Error_Final'] = np.where(
        regiones['Inv_Real_2026_Escalado'] != 0,
        (regiones['Monto_Final'] - regiones['Inv_Real_2026_Escalado'])
        / regiones['Inv_Real_2026_Escalado'],
        np.nan)

    regiones['_orden'] = regiones['Region'].apply(
        lambda r: ORDEN_REGIONES.index(r) if r in ORDEN_REGIONES else 99)
    regiones = regiones.sort_values('_orden').drop(columns=['_orden']).reset_index(drop=True)

    total_row = {
        'Region': 'TOTAL NACIONAL',
        'Inv_Real_2026': regiones['Inv_Real_2026'].sum(),
        'Inv_Real_2026_Escalado': regiones['Inv_Real_2026_Escalado'].sum(),
        'Monto_Modelo_Promedio': regiones['Monto_Modelo_Promedio'].sum(),
        'Monto_Final': regiones['Monto_Final'].sum(),
        'PNFH': regiones['PNFH'].sum(),
        'Fitosanitario': regiones['Fitosanitario'].sum(),
        'Proyectos': regiones['Proyectos'].sum(),
        'Otros': regiones['Otros'].sum(),
        'Error_Modelo_Promedio': (
            (regiones['Monto_Modelo_Promedio'].sum() - regiones['Inv_Real_2026_Escalado'].sum())
            / regiones['Inv_Real_2026_Escalado'].sum()
            if regiones['Inv_Real_2026_Escalado'].sum() != 0 else np.nan),
        'Error_Final': (
            (regiones['Monto_Final'].sum() - regiones['Inv_Real_2026_Escalado'].sum())
            / regiones['Inv_Real_2026_Escalado'].sum()
            if regiones['Inv_Real_2026_Escalado'].sum() != 0 else np.nan),
        'Departamentos': f"{df['Departamento'].nunique()} departamentos",
    }
    regiones = pd.concat([regiones, pd.DataFrame([total_row])], ignore_index=True)
    regiones = regiones[['Region', 'Inv_Real_2026', 'Inv_Real_2026_Escalado',
                         'Monto_Modelo_Promedio', 'Monto_Final',
                         'Error_Modelo_Promedio', 'Error_Final',
                         'PNFH', 'Fitosanitario', 'Proyectos', 'Otros',
                         'Departamentos']]
    return regiones


def main():
    """Ejecuta el proceso completo de generacion de entregables finales (Tarea T6).

    Coordina la carga de datos, la construccion de tablas de asignacion y validacion,
    la escritura de archivos CSV y Excel (05 y 07), la generacion de la evidencia
    comparativa (t6_antes_vs_despues.csv) y la verificacion de identidades presupuestales.

    Returns:
        int: Codigo 0 si el proceso finaliza con exito.
    """
    print("\n" + "=" * 60)
    print(" T6: ENTREGABLE FINAL — ASIGNACION CON VALORES REALES POR MODELO ")
    print("=" * 60)

    # ── Capturar valores viejos ANTES de sobrescribir 05 ────────────────────
    viejo = leer_archivo_viejo()
    if viejo is not None:
        print(f"\nValores viejos leidos de 05_asignacion_final.csv "
              f"({len(viejo)} departamentos)")
    else:
        print("\nNo se encontro el archivo 05 viejo; se usara Target_Inversion "
              "como referencia en t6_antes_vs_despues.")

    # ── Cargar insumos ──────────────────────────────────────────────────────
    share, t2, t3, t5 = cargar_datos()
    regiones = cargar_regiones()

    # ── Construir asignacion final ─────────────────────────────────────────
    asignacion, bolsa_total = construir_asignacion(share, t2, t3, t5)

    ruta_csv = RESULTS_DIR / '05_asignacion_final.csv'
    ruta_xlsx = RESULTS_DIR / '05_asignacion_final.xlsx'
    asignacion.to_csv(ruta_csv, index=False, columns=COLS_CSV)
    print(f"\n05_asignacion_final.csv  -> {ruta_csv}  ({asignacion.shape[0]} filas, "
          f"{len(COLS_CSV)} columnas)")

    hoja_asignacion = construir_hoja_asignacion(asignacion, regiones)
    with safe_excel_writer(ruta_xlsx) as writer:
        asignacion[COLS_HOJA_SIPSA].to_excel(
            writer, sheet_name='Produccion_SIPSA', index=False)
        hoja_asignacion.to_excel(
            writer, sheet_name='Asignacion_2027', index=False)
    print(f"05_asignacion_final.xlsx -> {writer.final_path or ruta_xlsx}  "
          f"(hojas 'Produccion_SIPSA' y 'Asignacion_2027')")

    # ── Construir y guardar validacion 07 ───────────────────────────────────
    validacion = construir_validacion(asignacion, regiones, bolsa_total)
    validacion_regiones = construir_validacion_region(validacion)

    ruta_07_xlsx = RESULTS_DIR / '07_validacion_modelo.xlsx'
    ruta_07_csv = RESULTS_DIR / '07_validacion_modelo.csv'
    with safe_excel_writer(ruta_07_xlsx) as writer:
        validacion.to_excel(writer, sheet_name='Por Departamento', index=False)
        validacion_regiones.to_excel(writer, sheet_name='Por Region', index=False)
    print(f"07_validacion_modelo.xlsx -> {writer.final_path or ruta_07_xlsx}")
    validacion.to_csv(ruta_07_csv, index=False)
    print(f"07_validacion_modelo.csv  -> {ruta_07_csv}  (hoja 'Por Departamento')")

    # ── Evidencia antes vs despues ─────────────────────────────────────────
    if viejo is not None:
        col_vieja = 'Valor_Viejo'
        if 'Asignacion_Final_Stacking' in viejo.columns:
            viejo = viejo.rename(columns={'Asignacion_Final_Stacking': 'Valor_Viejo'})
        elif 'Target_Inversion' in viejo.columns:
            viejo = viejo.rename(columns={'Target_Inversion': 'Valor_Viejo'})
        antes = viejo[['Departamento', 'Valor_Viejo']].copy()
        antes['Depto_Key'] = antes['Departamento'].apply(strip_accents).str.upper().str.strip()
        nuevo = asignacion[['Departamento', 'Monto_Final']].copy()
        nuevo['Depto_Key'] = nuevo['Departamento'].apply(strip_accents).str.upper().str.strip()
        antes_despues = antes.merge(nuevo[['Depto_Key', 'Monto_Final']], on='Depto_Key', how='left')
        antes_despues['Valor_Nuevo'] = antes_despues['Monto_Final']
        antes_despues = antes_despues[['Departamento', 'Valor_Viejo', 'Valor_Nuevo']]
        antes_despues = antes_despues.sort_values('Departamento').reset_index(drop=True)
    else:
        antes_despues = share[['Departamento']].copy()
        antes_despues['Valor_Viejo'] = share['Target_Inversion']
        antes_despues = antes_despues.merge(
            asignacion[['Departamento', 'Monto_Final']].rename(
                columns={'Monto_Final': 'Valor_Nuevo'}),
            on='Departamento', how='left')
        antes_despues = antes_despues.sort_values('Departamento').reset_index(drop=True)

    ruta_t6 = EVIDENCIA_DIR / 't6_antes_vs_despues.csv'
    antes_despues.to_csv(ruta_t6, index=False)
    # Tolerancia de $1 peso colombiano por diferencias de redondeo numerico
    n_cambiados = int(((antes_despues['Valor_Viejo'] - antes_despues['Valor_Nuevo']).abs() > 1).sum())
    print(f"t6_antes_vs_despues.csv   -> {ruta_t6}  "
          f"({n_cambiados}/{len(antes_despues)} departamentos cambiaron)")

    # ── Verificaciones y resumen en consola ────────────────────────────────
    # Verificamos si los modelos difieren con un margen de tolerancia de $1 peso por redondeo
    ridge_rf = (asignacion['Asignacion_Ridge'] - asignacion['Asignacion_RF']).abs() > 1
    ridge_prom = (asignacion['Asignacion_Ridge'] - asignacion['Asignacion_Modelo_Promedio']).abs() > 1
    rf_prom = (asignacion['Asignacion_RF'] - asignacion['Asignacion_Modelo_Promedio']).abs() > 1
    n_dif_par = int((ridge_rf | ridge_prom | rf_prom).sum())
    n_dif_triple = int((ridge_rf & ridge_prom & rf_prom).sum())

    suma_final = asignacion['Monto_Final'].sum()
    suma_total_recibido = asignacion['Total_Recibido'].sum()
    diff_rel = abs(suma_total_recibido - bolsa_total) / bolsa_total

    suma_pnfh = asignacion['PNFH'].sum()
    suma_fito = asignacion['Fitosanitario'].sum()
    suma_proyectos = asignacion['Proyectos'].sum()
    suma_otros = asignacion['Otros'].sum()
    suma_target = asignacion['Target_Inversion'].sum()
    n_cumple_piso = int(asignacion['Cumple_Piso'].sum())

    print("\n" + "=" * 60)
    print(" RESUMEN DE VERIFICACION ")
    print("=" * 60)
    print(f"\nBolsa 2027:                         COP ${bolsa_total:,.2f}")
    print(f"Suma Total_Recibido:                COP ${suma_total_recibido:,.2f}")
    print(f"Diferencia relativa:                {diff_rel:.2e}  "
          f"({'OK' if diff_rel < 1e-6 else 'FALLA'})")
    print(f"Suma Monto_Final:                   COP ${suma_final:,.2f}  "
          f"(= BOLSA - Otros)")
    print(f"Suma Target_Inversion (reescalado): COP ${suma_target:,.2f}  "
          f"(escala bolsa neta 2027)")
    print(f"Departamentos que cumplen piso legal: {n_cumple_piso}/{len(asignacion)}")
    print(f"\nDesagregacion (etapas de la cascada):")
    print(f"  Fitosanitario total: COP ${suma_fito:>15,.2f}")
    print(f"  Proyectos total:     COP ${suma_proyectos:>15,.2f}")
    print(f"  PNFH total:          COP ${suma_pnfh:>15,.2f}")
    print(f"  Otros total:         COP ${suma_otros:>15,.2f}")
    print(f"  Fito + Proyectos + PNFH = COP ${suma_fito + suma_proyectos + suma_pnfh:>15,.2f}"
          f"  (= Monto_Final)")
    print(f"  Suma Total_Recibido       = COP ${suma_total_recibido:>15,.2f}"
          f"  (= Monto_Final + Otros)")
    print("\nCasos clave de la cascada (fomento especial y piso cero):")
    for d in ['CHOCO', 'SUCRE']:
        fila_d = asignacion[asignacion['Departamento'] == d]
        if not fila_d.empty:
            f = fila_d.iloc[0]
            print(f"  {d:10s} PNFH: piso COP ${f['PNFH_Piso']:>13,.0f} + "
                  f"equidad COP ${f['PNFH_Equidad']:>13,.0f} + "
                  f"fomento COP ${f['PNFH_Fomento']:>13,.0f} = COP ${f['PNFH_Total']:>13,.0f}")
            print(f"  {'':10s} Total_Recibido COP ${f['Total_Recibido']:>13,.0f} "
                  f"(otros COP ${f['Otros_Alianzas']:,.0f}, piso COP ${f['Piso_Legal_50']:,.0f})")
    print(f"\nDepartamentos con las 3 columnas de modelo DISTINTAS (Ridge != RF != Promedio): "
          f"{n_dif_triple}/{len(asignacion)}")
    print(f"Departamentos con al menos una columna de modelo distinta: {n_dif_par}/{len(asignacion)}")

    print("\nEvidencia del cambio (antes -> despues) para Choco y Antioquia:")
    for d in ['CHOCO', 'ANTIOQUIA']:
        fila = antes_despues[antes_despues['Departamento'] == d]
        if not fila.empty:
            f = fila.iloc[0]
            print(f"  {d:12s} antes COP ${f['Valor_Viejo']:>15,.0f} "
                  f"-> despues COP ${f['Valor_Nuevo']:>15,.0f}")

    print("\nError por modelo (validacion 07, promedio de la hoja por departamento):")
    err_mp = validacion['Error_Modelo_Promedio'].abs().mean()
    err_f = validacion['Error_Final'].abs().mean()
    print(f"  |Error_Modelo_Promedio| medio = {err_mp:.4f}")
    print(f"  |Error_Final| medio         = {err_f:.4f}")

    print("\n" + "=" * 60)
    print(" T6 COMPLETADO OK ")
    print("=" * 60)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
