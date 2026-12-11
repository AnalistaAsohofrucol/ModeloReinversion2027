r"""Transformación y preparación de datos para el modelo de inversión.

Este módulo centraliza las operaciones de limpieza, estandarización y estructuración
de datos previas al cálculo presupuestal y al entrenamiento de modelos:

1. Estandarización departamental:
   Normaliza nombres de departamentos a una nomenclatura canónica compatible
   con la codificación DIVIPOLA (eliminación de tildes, prefijos administrativos
   y corrección de variantes frecuentes como 'VALLE' o 'NORTE SANTANDER').

2. Consolidación subregional:
   Fusiona entidades territoriales especiales en sus departamentos correspondientes:
   - Bogotá D.C. se consolida en Cundinamarca (sede fiscal sin producción agrícola).
   - Urabá se consolida en Antioquia (subregión con recaudo propio pero sin series
     independientes de producción o abastecimiento).

3. Separación por grupos de frutas y hortalizas:
   Clasifica los conceptos de recaudo y volumen de producción en dos canastas
   agrícolas principales (Frutas vs. Hortalizas), repartiendo proporcionalmente
   las categorías mixtas residuales.

4. Construcción del dataset y features de Machine Learning:
   Integra las proyecciones 2027 (producción EVAS, área, recaudo por domicilio
   y origen), volúmenes mayoristas SIPSA y métricas de productores atendidos
   (PNFH).

5. Cálculo de participaciones relativas (shares) e índice de equidad:
   Calcula la participación porcentual de cada departamento en producción,
   abastecimiento comercial y fomento (fuga de recaudo origen vs. domicilio),
   aplicando la regla 50/50 de asignación presupuestal sobre los 27 departamentos
   del modelo.
"""

import os
import numpy as np
import pandas as pd
from src.config import (
    PROCESSED_DIR, EXCLUDED_SUR_ORIENTE, EXCLUDED_ISLAS, EXCLUDED_SIN_RECAUDO,
    WEIGHT_PRODUCTION, WEIGHT_SIPSA, WEIGHT_FOMENTO,
    LEGAL_SPLIT_RATIO, CONTROL_MODELO_PATH, CONTROL_MODELO_SHEET,
)


# ── Department name cleaning ──────────────────────────────────────────────────


def clean_depto_name(text):
    """Limpia y estandariza nombres de departamentos a su formato canónico.

    Convierte el texto a mayúsculas, remueve acentos, elimina prefijos
    administrativos ('DEPARTAMENTO', 'SUB REGION', 'ARCHIPIELAGO DE') y
    unifica variantes frecuentes hacia nombres estándar alineados con DIVIPOLA.

    Args:
        text (Any): Valor original o cadena de texto con el nombre departamental.

    Returns:
        str: Nombre canónico normalizado, o cadena vacía si el valor es nulo
            o corresponde a un totalizador.
    """
    if pd.isna(text):
        return ""
    t = str(text).upper().strip()
    if 'TOTAL' in t:
        return ""
    t = t.replace('ARCHIPIELAGO DE ', '').replace('ARCHIPIÉLAGO DE ', '')
    t = t.replace('DEPARTAMENTO', '').replace('SUB REGIÓN', '').replace('SUB REGION', '').replace('-', '').strip()
    t = t.replace('Á', 'A').replace('É', 'E').replace('Í', 'I').replace('Ó', 'O').replace('Ú', 'U')
    t = t.replace('SUB REGION', '')
    if 'BOGOTA' in t:
        t = 'BOGOTA'
    elif 'NO DEFINIDO' in t or 'N:A' in t:
        t = 'N.A.'
    elif 'ANDRES' in t or 'PROVIDENCIA' in t:
        t = 'SAN ANDRES'
    # Mapeos exactos de variantes frecuentes en las fuentes 2027
    # (Data_Parametros_2027.xlsx): la hoja de recaudo usa la forma corta.
    if t == 'NORTE SANTANDER':
        t = 'NORTE DE SANTANDER'
    elif t == 'VALLE':
        t = 'VALLE DEL CAUCA'
    return t


# ── Structural split: Frutas vs Hortalizas ────────────────────────────────────


def structural_split(origen_df):
    """Separa el recaudo por origen en grupos de frutas y hortalizas.

    Filtra los registros departamentales y clasifica las columnas de recaudo
    según palabras clave de productos. El recaudo de 'Otras Frutas y Hortalizas'
    se distribuye de forma proporcional a la participación observada de frutas
    y hortalizas puras en cada departamento (o 50/50 si no hubo recaudo previo).

    Args:
        origen_df (pd.DataFrame): Datos de recaudo por origen con columnas por producto.

    Returns:
        pd.DataFrame: Copia de los datos por departamento con las columnas
            agregadas `Recaudo_Frutas` y `Recaudo_Hortalizas`.
    """
    print("[2/5] Aplicando Regla de Negocio: Segmentación Frutas vs Hortalizas desde Recaudo Origen...")

    origen_split = origen_df[
        origen_df['CONCEPTO'].str.contains('^DEPARTAMENTO|^SUB REGI', regex=True, na=False)
    ].copy()

    def _clean_depto(text):
        """Limpia el nombre de departamento en registros de recaudo por origen."""
        t = str(text).upper().strip()
        if 'TOTAL' in t:
            return ""
        t = t.replace('DEPARTAMENTO', '').replace('SUB REGIÓN', '').replace('SUB REGION', '').replace('-', '').strip()
        t = t.replace('Á', 'A').replace('É', 'E').replace('Í', 'I').replace('Ó', 'O').replace('Ú', 'U')
        t = t.replace('SUB REGION', '')
        if 'BOGOTA' in t:
            t = 'BOGOTA'
        elif 'NO DEFINIDO' in t or 'N:A' in t:
            t = 'N.A.'
        return t

    origen_split['Departamento_Limpio'] = origen_split['CONCEPTO'].apply(_clean_depto)

    frutas_keywords = ['AGUACATE HASS', 'PLATANO', 'AGUACATE', 'LIMON', 'MANGO', 'ARANDANO',
                       'GULUPA', 'NARANJA', 'TOMATE DE ARBOL', 'PIÑA', 'PIA', 'FRESA', 'MARACUYA',
                       'PAPAYA', 'UCHUVA', 'LIMA TAHITI']
    hortalizas_keywords = ['TOMATE', 'LECHUGA', 'CEBOLLA DE BULBO', 'ZANAHORIA',
                           'CHAMPINONES', 'CHAMPIONES', 'HONGOS', 'CEBOLLA DE RAMA', 'PIMENTON']

    cols_frutas = []
    cols_hortalizas = []
    col_otras = None

    for c in origen_df.columns:
        if 'VALOR' in c.upper():
            if 'OTRAS FRUTAS Y HORTALIZAS' in c.upper():
                col_otras = c
                continue
            if 'NO SUJETOS' in c.upper() or 'RECAUDO TOTAL' in c.upper():
                continue
            if 'TOMATE DE ARBOL' in c.upper():
                cols_frutas.append(c)
                continue
            elif 'TOMATE' in c.upper() and 'ARBOL' not in c.upper():
                cols_hortalizas.append(c)
                continue
            is_fruta = any(fk in c.upper() for fk in frutas_keywords)
            is_hortaliza = any(hk in c.upper() for hk in hortalizas_keywords)
            if is_fruta:
                cols_frutas.append(c)
            elif is_hortaliza:
                cols_hortalizas.append(c)

    origen_split[cols_frutas] = origen_split[cols_frutas].fillna(0)
    origen_split[cols_hortalizas] = origen_split[cols_hortalizas].fillna(0)

    origen_split['Recaudo_Frutas_Puro'] = origen_split[cols_frutas].sum(axis=1)
    origen_split['Recaudo_Hortalizas_Puro'] = origen_split[cols_hortalizas].sum(axis=1)

    if col_otras:
        origen_split[col_otras] = origen_split[col_otras].fillna(0)
        total_puro = origen_split['Recaudo_Frutas_Puro'] + origen_split['Recaudo_Hortalizas_Puro']
        ratio_f = np.where(total_puro > 0, origen_split['Recaudo_Frutas_Puro'] / total_puro, 0.5)
        ratio_h = np.where(total_puro > 0, origen_split['Recaudo_Hortalizas_Puro'] / total_puro, 0.5)
        origen_split['Recaudo_Frutas'] = origen_split['Recaudo_Frutas_Puro'] + (origen_split[col_otras] * ratio_f)
        origen_split['Recaudo_Hortalizas'] = origen_split['Recaudo_Hortalizas_Puro'] + (origen_split[col_otras] * ratio_h)
    else:
        origen_split['Recaudo_Frutas'] = origen_split['Recaudo_Frutas_Puro']
        origen_split['Recaudo_Hortalizas'] = origen_split['Recaudo_Hortalizas_Puro']

    return origen_split


# ── Feature engineering: consolidated dataset with equity index ────────────────


def build_ml_dataset(sipsa_df, domicilio_df, origen_split, domicilio_split,
                     projections=None, resumen=None):
    r"""Construye el dataset consolidado a nivel departamental para análisis y modelado.

    Integra volúmenes de abastecimiento SIPSA, recaudo histórico y proyectado
    (domicilio y origen), proyecciones agrícolas 2027 y métricas de productores
    PNFH. Aplica la consolidación de Urabá en Antioquia y Bogotá en Cundinamarca,
    añade la inversión real histórica 2026 para auditoría, y calcula el índice
    de equidad de 3 componentes junto con la asignación presupuestal 50/50.

    Para el detalle conceptual del índice de equidad y su justificación técnica,
    consultar `docs/scripts/metodologia_indice_equidad.md`.

    Args:
        sipsa_df (pd.DataFrame): Registro de volúmenes mayoristas SIPSA.
        domicilio_df (pd.DataFrame): Base histórica de recaudo domiciliado.
        origen_split (pd.DataFrame): Recaudo por origen desagregado por frutas y hortalizas.
        domicilio_split (pd.DataFrame): Recaudo por domicilio por departamento.
        projections (dict, optional): Tablas proyectadas 2027 de producción, área y
            recaudo generadas por `load_projections()`. Requerido en producción.
        resumen (dict, optional): Información histórica del Fondo con la serie
            de productores PNFH por departamento generada por `load_resumen_inversion()`.

    Returns:
        pd.DataFrame: Dataset estructurado por departamento con variables predictivas,
            indicadores de equidad, presupuestos y meta de inversión.

    Raises:
        ValueError: Si `projections` es None, ya que el flujo requiere las proyecciones 2027.
    """
    print("[3/5] Generando Variables (Feature Engineering) para ML...")

    # ── Merge all departments ───────────────────────────────────────────
    deptos_sipsa = [clean_depto_name(x) for x in sipsa_df['Departamento Origen'].dropna().unique()] \
        if 'Departamento Origen' in sipsa_df.columns else []
    deptos_origen = [clean_depto_name(x) for x in origen_split['Departamento_Limpio'].dropna().unique()]
    master_deptos = sorted(list(set(deptos_sipsa + deptos_origen)))
    master_deptos = [d for d in master_deptos if d != '']

    dataset = pd.DataFrame({'Depto_Clean': master_deptos, 'Departamento': master_deptos})

    # ── SIPSA volume: split into Frutas / Hortalizas ────────────────────
    if 'Año' in sipsa_df.columns:
        sipsa_2026 = sipsa_df[sipsa_df['Año'] == 2026]
        if sipsa_2026.empty:
            sipsa_2026 = sipsa_df
    else:
        sipsa_2026 = sipsa_df

    # Total SIPSA
    vol_por_depto = sipsa_2026.groupby('Departamento Origen')['Toneladas Abastecidas'].sum().reset_index()
    vol_por_depto['Depto_Clean'] = vol_por_depto['Departamento Origen'].apply(clean_depto_name)
    vol_por_depto = vol_por_depto.groupby('Depto_Clean')['Toneladas Abastecidas'].sum().reset_index()
    dataset = pd.merge(dataset, vol_por_depto, on='Depto_Clean', how='left')
    dataset.rename(columns={'Toneladas Abastecidas': 'Volumen_SIPSA_Total'}, inplace=True)

    # SIPSA Frutas / Hortalizas
    if 'Grupo Ajustado' in sipsa_2026.columns:
        for grupo, col_name in [('FRUTA', 'SIPSA_Frutas'), ('VERDURAS Y HORTALIZAS', 'SIPSA_Hortalizas')]:
            grupo_df = sipsa_2026[sipsa_2026['Grupo Ajustado'] == grupo]
            vol_grupo = grupo_df.groupby('Departamento Origen')['Toneladas Abastecidas'].sum().reset_index()
            vol_grupo['Depto_Clean'] = vol_grupo['Departamento Origen'].apply(clean_depto_name)
            vol_grupo = vol_grupo.groupby('Depto_Clean')['Toneladas Abastecidas'].sum().reset_index()
            vol_grupo.rename(columns={'Toneladas Abastecidas': col_name}, inplace=True)
            dataset = pd.merge(dataset, vol_grupo[['Depto_Clean', col_name]], on='Depto_Clean', how='left')
    else:
        dataset['SIPSA_Frutas'] = dataset['Volumen_SIPSA_Total'] * 0.5
        dataset['SIPSA_Hortalizas'] = dataset['Volumen_SIPSA_Total'] * 0.5

    # ── Recaudo Origen ─────────────────────────────────────────────────
    origen_base = origen_split.copy()
    origen_base['Recaudo_Origen_Antes'] = origen_base['Recaudo_Frutas'] + origen_base['Recaudo_Hortalizas']
    dataset = pd.merge(dataset, origen_base[['Departamento_Limpio', 'Recaudo_Origen_Antes']],
                       left_on='Depto_Clean', right_on='Departamento_Limpio', how='left')
    dataset.drop(columns=['Departamento_Limpio'], inplace=True, errors='ignore')

    # ── Recaudo Domicilio ──────────────────────────────────────────────
    dataset = pd.merge(dataset, domicilio_split[['Depto_Clean', 'Recaudo_Domicilio']], on='Depto_Clean', how='left')
    dataset.fillna(0, inplace=True)

    # ── Productores PNFH por departamento (features predictivas) ───────
    if resumen is not None:
        dataset = _merge_productores_features(dataset, resumen['productores_por_depto'])

    dataset = dataset[dataset['Depto_Clean'] != 'N.A.'].copy()

    # ── Apply 2027 projections ──────────────────────────────────────────
    if projections is None:
        raise ValueError(
            "projections=None: el pipeline requiere las proyecciones 2027 de "
            "load_projections(). El fallback legacy EVAS fue eliminado."
        )
    print("    -> Usando proyecciones 2027 segmentadas (Frutas / Hortalizas)")
    dataset = _apply_projections(dataset, projections)

    dataset.fillna(0, inplace=True)

    # ── Consolidar URABA en ANTIOQUIA (subregión → departamento) ──────
    #    Urabá es una subregión de Antioquia. Tiene recaudo domicilio/origen
    #    propio pero producción/área/SIPSA solo existen a nivel departamental,
    #    por lo que aparecía con producción 0 distorsionando el índice.
    _consolidate_uraba_into_antioquia(dataset)

    # ── Consolidar BOGOTA en CUNDINAMARCA (distrito fiscal → departamento) ─
    #    En el modelo de control real (Control_modelo_2026), Bogotá no aparece
    #    como entidad separada - se trata como parte de Cundinamarca.
    #    Bogotá concentra ~22% del recaudo domiciliado nacional pero tiene
    #    producción 0, distorsionando el índice de equidad como entidad separada.
    _consolidate_bogota_into_cundinamarca(dataset)

    # ── Inversión real 2026 per department (ML audit target) ─────────────
    #    Inv_Real_2026 se mapea desde Control_modelo_2026 (columna
    #    'Inversión Total'). Es el target de ENTRENAMIENTO/VALIDACIÓN del ML:
    #    el modelo actúa como auditor, demostrando que los factores del índice
    #    explican la inversión real del Fondo. La asignación mecánica
    #    (Target_Inversion) no se usa para entrenar ML (era circular).
    dataset = _merge_inv_real_2026(dataset)

    # ── Total nacional domicilio (para regla 50/50) ─────────────────────
    if projections is not None and 'domicilio' in projections:
        total_nacional_domicilio = projections['domicilio']['Recaudo_Domicilio_2027'].sum()
    else:
        total_nacional_domicilio = _calc_total_nacional_domicilio(domicilio_df, dataset)

    # ── ARQUITECTURA 50/50 ─────────────────────────────────────────────
    dataset['Presupuesto_Legal'] = dataset['Recaudo_Domicilio'] * LEGAL_SPLIT_RATIO
    bolsa_equidad_nacional = total_nacional_domicilio * LEGAL_SPLIT_RATIO

    # ── Índice de Equidad: 3 componentes (Escenario S1) ────────────────────
    #
    #   Fórmula:
    #     Indice_Equidad_d = w_Prod · sP_d + w_SIPSA · sS_d + w_Fomento · sF_d
    #
    #   donde:
    #     sP_d = Produccion_EVAS_d / Σ_d Produccion_EVAS_d
    #     sS_d = Volumen_SIPSA_Total_d / Σ_d Volumen_SIPSA_Total_d
    #     sF_d = max(0, Recaudo_Origen_d - Recaudo_Domicilio_d)
    #            / Σ_d max(0, Recaudo_Origen_d - Recaudo_Domicilio_d)
    #     w_Prod = 0.40, w_SIPSA = 0.30, w_Fomento = 0.30
    #
    #   Contexto de política (decisión de la Junta — ver
    #   docs/scripts/metodologia_indice_equidad.md):
    #     El piso mínimo del 50% (Ley 118/1994, Art. 8) se calcula sobre el
    #     recaudo DOMICILIADO. La distorsión origen/domicilio (sesgo de sede
    #     fiscal) se corrige DENTRO del índice con el componente de Fomento,
    #     construido a partir de la fuga monetaria negativa.
    #
    #   Justificación estadística (Escenario S1):
    #     1. El índice de 2 componentes (50/50) correlaciona 0.721 con el recaudo
    #        domiciliado → contaminado por el sesgo de sede fiscal.
    #     2. S1 reduce esa correlación a 0.453 y mantiene alineación razonable
    #        con la inversión real 2026 (0.719). Mueve 24.4% de la bolsa.
    #     3. sF solo da peso a departamentos con fuga negativa (Origen >
    #        Domicilio): 16 de los 27 departamentos del modelo (Tolima, Huila,
    #        Quindío, Chocó, Nariño, etc.).
    #
    #   Fuga_Neta (Domicilio - Origen, con signo) se mantiene como feature
    #   predictiva aparte (no entra en el índice).
    # ─────────────────────────────────────────────────────────────────────
    sum_prod = dataset['Produccion_EVAS'].sum()
    dataset['sP'] = dataset['Produccion_EVAS'] / sum_prod if sum_prod > 0 else 0

    sum_sipsa = dataset['Volumen_SIPSA_Total'].sum()
    dataset['sS'] = dataset['Volumen_SIPSA_Total'] / sum_sipsa if sum_sipsa > 0 else 0

    # Fomento component: only departments with a negative monetary leak
    # (Origen > Domicilio) get weight, normalized by the sum of positives.
    fuga_positiva_origen = np.maximum(
        dataset['Recaudo_Origen_Antes'] - dataset['Recaudo_Domicilio'], 0
    )
    sum_fomento = fuga_positiva_origen.sum()
    dataset['sF'] = fuga_positiva_origen / sum_fomento if sum_fomento > 0 else 0

    # Asegurar que Fuga_Neta existe como feature
    if 'Fuga_Neta' not in dataset.columns:
        dataset['Fuga_Neta'] = dataset['Recaudo_Domicilio'] - dataset['Recaudo_Origen_Antes']

    # 3-component index (Producción 40%, SIPSA 30%, Fomento 30%)
    dataset['Indice_Equidad'] = (
        WEIGHT_PRODUCTION * dataset['sP']
        + WEIGHT_SIPSA * dataset['sS']
        + WEIGHT_FOMENTO * dataset['sF']
    )

    dataset['Presupuesto_Equidad'] = bolsa_equidad_nacional * dataset['Indice_Equidad']
    dataset['Target_Inversion'] = dataset['Presupuesto_Legal'] + dataset['Presupuesto_Equidad']

    # Drop intermediate share columns (keep Indice_Equidad y Fuga_Neta)
    share_cols = ['sP', 'sS', 'sF']
    dataset.drop(columns=[c for c in share_cols if c in dataset.columns], inplace=True, errors='ignore')
    return dataset


# ── Helper: apply 2027 projections ───────────────────────────────────────────


def _merge_productores_features(dataset, productores):
    """Calcula variables de productores PNFH por departamento y las integra al dataset.

    Genera tres variables predictivas basadas en el historial del Fondo:
    - `Productores_2026`: Productores atendidos en el último año disponible.
    - `Productores_Prom`: Promedio 2017-2026 (los valores en cero cuentan; los nulos
      se descartan para conservar el promedio de años con registro).
    - `Productores_Tendencia`: Pendiente de la tendencia lineal por año. Si hay menos
      de 2 años observados o la suma es 0, la tendencia se define en 0.

    Args:
        dataset (pd.DataFrame): Dataset base con columna `Depto_Clean`.
        productores (pd.DataFrame): Datos históricos de productores atendidos con
            columnas `Depto_Clean`, `Anio` y `Productores_Atendidos`.

    Returns:
        pd.DataFrame: Dataset enriquecido con las columnas `Productores_2026`,
            `Productores_Prom` y `Productores_Tendencia`.
    """

    def _calc(g):
        """Calcula el último valor, promedio y tendencia para un departamento."""
        g = g.dropna(subset=['Productores_Atendidos']).sort_values('Anio')
        if g.empty:
            return pd.Series({'Productores_2026': 0.0, 'Productores_Prom': 0.0,
                              'Productores_Tendencia': 0.0})
        ultimo = g['Productores_Atendidos'].iloc[-1]
        promedio = g['Productores_Atendidos'].mean()
        if len(g) >= 2 and g['Productores_Atendidos'].sum() > 0:
            pendiente = float(np.polyfit(g['Anio'].astype(float),
                                         g['Productores_Atendidos'].astype(float), 1)[0])
        else:
            pendiente = 0.0
        return pd.Series({'Productores_2026': ultimo, 'Productores_Prom': promedio,
                          'Productores_Tendencia': pendiente})

    feats = productores.groupby('Depto_Clean', group_keys=False).apply(_calc).reset_index()
    dataset = pd.merge(dataset, feats, on='Depto_Clean', how='left')
    print("    -> Productores PNFH por departamento integrados como features (2026/Prom/Tendencia)")
    return dataset


def _apply_projections(dataset, projections):
    """Integra las proyecciones 2027 de producción, área y recaudo al dataset.

    Actualiza las variables de producción y área (totales y desagregadas por
    frutas y hortalizas) a partir de proyecciones Holt-Winters, y reemplaza los
    valores de recaudo por domicilio y origen con sus proyecciones 2027.

    Args:
        dataset (pd.DataFrame): Dataset base con columna `Depto_Clean`.
        projections (dict): Diccionario con DataFrames de proyecciones 2027 para
            producción, área, recaudo de domicilio y recaudo por origen.

    Returns:
        pd.DataFrame: Dataset con las columnas proyectadas añadidas o actualizadas.
    """

    # ── Producción: total + frutas + hortalizas ─────────────────────────
    for key, col_name in [
        ('produccion', 'Produccion_EVAS'),
        ('produccion_frutas', 'Produccion_Frutas'),
        ('produccion_hortalizas', 'Produccion_Hortalizas'),
    ]:
        if key in projections:
            val_col = [c for c in projections[key].columns
                       if '2027' in c and c != 'R2']
            if val_col:
                df = projections[key][['Departamento', val_col[0]]].copy()
                df['Depto_Clean'] = df['Departamento'].apply(clean_depto_name)
                df = df.groupby('Depto_Clean')[val_col[0]].sum().reset_index()
                df.rename(columns={val_col[0]: col_name}, inplace=True)
                dataset = pd.merge(dataset, df[['Depto_Clean', col_name]], on='Depto_Clean', how='left')

    # ── Área: total + frutas + hortalizas ───────────────────────────────
    for key, col_name in [
        ('area', 'Area_EVAS'),
        ('area_frutas', 'Area_Frutas'),
        ('area_hortalizas', 'Area_Hortalizas'),
    ]:
        if key in projections:
            val_col = [c for c in projections[key].columns
                       if '2027' in c and c != 'R2']
            if val_col:
                df = projections[key][['Departamento', val_col[0]]].copy()
                df['Depto_Clean'] = df['Departamento'].apply(clean_depto_name)
                df = df.groupby('Depto_Clean')[val_col[0]].sum().reset_index()
                df.rename(columns={val_col[0]: col_name}, inplace=True)
                dataset = pd.merge(dataset, df[['Depto_Clean', col_name]], on='Depto_Clean', how='left')

    # ── Domicilio 2027 projection (replaces Recaudo_Domicilio) ───────────
    if 'domicilio' in projections:
        dom = projections['domicilio']
        # Drop existing domicilio column to avoid _x/_y suffix collision
        dataset.drop(columns=['Recaudo_Domicilio'], inplace=True, errors='ignore')
        dataset = pd.merge(dataset, dom[['Depto_Clean', 'Recaudo_Domicilio_2027']],
                           on='Depto_Clean', how='left')
        dataset.rename(columns={'Recaudo_Domicilio_2027': 'Recaudo_Domicilio'}, inplace=True)

    # ── Origen 2027 projection (replaces Recaudo_Origen_Antes) ──────────
    if 'origen' in projections:
        for key, col in [
            ('origen', 'Recaudo_Origen_Antes'),
        ]:
            if key in projections:
                val_col = [c for c in projections[key].columns
                           if '2027' in c and c != 'R2']
                if val_col:
                    ori = projections[key][['Departamento', val_col[0]]].copy()
                    ori['Depto_Clean'] = ori['Departamento'].apply(clean_depto_name)
                    ori = ori.groupby('Depto_Clean')[val_col[0]].sum().reset_index()
                    ori.rename(columns={val_col[0]: col}, inplace=True)
                    # Drop existing column to avoid _x/_y suffix collision
                    dataset.drop(columns=[col], inplace=True, errors='ignore')
                    dataset = pd.merge(dataset, ori[['Depto_Clean', col]], on='Depto_Clean', how='left')

    # ── Ensure all required columns exist (fill missing with 0) ────────
    required_cols = ['Produccion_EVAS', 'Produccion_Frutas', 'Produccion_Hortalizas',
                     'Area_EVAS', 'Area_Frutas', 'Area_Hortalizas']
    for col in required_cols:
        if col not in dataset.columns:
            dataset[col] = 0.0
    return dataset


def _consolidate_uraba_into_antioquia(dataset):
    """Consolida los valores de Urabá dentro de Antioquia y retira la fila independiente.

    Urabá es una subregión administrativa que reporta recaudo propio, pero las
    estadísticas oficiales de producción agrícola, área y SIPSA solo existen a nivel
    departamental para Antioquia. La consolidación evita registrar a Urabá con
    producción en cero y unifica la información en la entidad departamental.

    Args:
        dataset (pd.DataFrame): Dataset que contiene filas para 'URABA' y 'ANTIOQUIA'.
            Se modifica directamente en su lugar (in-place).

    Returns:
        None
    """
    if 'URABA' not in dataset['Depto_Clean'].values:
        return
    if 'ANTIOQUIA' not in dataset['Depto_Clean'].values:
        return

    uraba_idx = dataset[dataset['Depto_Clean'] == 'URABA'].index[0]
    anti_idx = dataset[dataset['Depto_Clean'] == 'ANTIOQUIA'].index[0]

    numeric_cols = dataset.select_dtypes(include=[np.number, 'int64', 'float64']).columns
    for col in numeric_cols:
        dataset.loc[anti_idx, col] = dataset.loc[anti_idx, col] + dataset.loc[uraba_idx, col]

    dataset.drop(index=[uraba_idx], inplace=True)
    dataset.reset_index(drop=True, inplace=True)
    print("    -> Urabá consolidado en Antioquia")


def _merge_inv_real_2026(dataset):
    """Incorpora la inversión ejecutada 2026 por departamento desde la hoja de control.

    Lee la columna 'Inversión Total' de la hoja oficial de control y la asocia
    al dataset mediante nombres canónicos. Esta cifra (`Inv_Real_2026`) sirve como
    variable objetivo para evaluar y auditar la coherencia del modelo frente a
    las asignaciones históricas del Fondo.

    Args:
        dataset (pd.DataFrame): Dataset base con la columna `Depto_Clean`.

    Returns:
        pd.DataFrame: Dataset con la columna `Inv_Real_2026` integrada.
    """
    ctrl = pd.read_excel(CONTROL_MODELO_PATH, sheet_name=CONTROL_MODELO_SHEET)
    ctrl['Depto_Clean'] = ctrl['Departamento'].apply(clean_depto_name)
    ctrl = ctrl[ctrl['Depto_Clean'] != ''].copy()
    inv_real = ctrl.groupby('Depto_Clean')['Inversión Total'].sum().reset_index()
    inv_real.rename(columns={'Inversión Total': 'Inv_Real_2026'}, inplace=True)
    dataset = pd.merge(dataset, inv_real, on='Depto_Clean', how='left')
    dataset['Inv_Real_2026'] = dataset['Inv_Real_2026'].fillna(0)
    return dataset


def _consolidate_bogota_into_cundinamarca(dataset):
    """Consolida las cifras de Bogotá D.C. dentro de Cundinamarca y remueve la fila de Bogotá.

    Bogotá D.C. concentra cerca del 22% del recaudo domiciliado nacional por ser sede
    social de grandes contribuyentes, pero no registra hectáreas ni producción agrícola.
    Para evitar distorsiones en los índices y mantener consistencia con la hoja de control,
    sus cifras se consolidan dentro de Cundinamarca.

    Args:
        dataset (pd.DataFrame): Dataset que contiene filas para 'BOGOTA' y 'CUNDINAMARCA'.
            Se modifica directamente en su lugar (in-place).

    Returns:
        None
    """
    if 'BOGOTA' not in dataset['Depto_Clean'].values:
        return
    if 'CUNDINAMARCA' not in dataset['Depto_Clean'].values:
        return

    bog_idx = dataset[dataset['Depto_Clean'] == 'BOGOTA'].index[0]
    cun_idx = dataset[dataset['Depto_Clean'] == 'CUNDINAMARCA'].index[0]

    numeric_cols = dataset.select_dtypes(include=[np.number, 'int64', 'float64']).columns
    for col in numeric_cols:
        dataset.loc[cun_idx, col] = dataset.loc[cun_idx, col] + dataset.loc[bog_idx, col]

    dataset.drop(index=[bog_idx], inplace=True)
    dataset.reset_index(drop=True, inplace=True)
    print("    -> Bogotá consolidado en Cundinamarca")


def _calc_total_nacional_domicilio(domicilio_df, dataset):
    """Calcula el total nacional presupuestado por domicilio a partir del consolidado histórico.

    Busca la fila totalizadora nacional dentro de la hoja histórica de domicilio; si no
    la encuentra, calcula la suma directa de la columna `Recaudo_Domicilio` en el dataset.

    Args:
        domicilio_df (pd.DataFrame): Base histórica de recaudo por domicilio.
        dataset (pd.DataFrame): Dataset en construcción con la columna `Recaudo_Domicilio`.

    Returns:
        float: Monto total nacional por recaudo domiciliado.
    """
    try:
        recaudo_col_dom = [c for c in domicilio_df.columns
                           if 'RECAUDO TOTAL' in str(c).upper() and 'VALOR' in str(c).upper()][0]
    except IndexError:
        recaudo_col_dom = [c for c in domicilio_df.columns
                           if 'VALORES PRESUPUESTADOS' in str(c).upper()
                           or 'PROYECCIÓN INGRESOS' in str(c).upper()][0]
    fila_total_dom = domicilio_df[
        domicilio_df['CONCEPTO'].astype(str).str.contains('TOTAL RECAUDO REGIONALIZADO', case=False, na=False)
    ]
    if not fila_total_dom.empty:
        total_nacional_domicilio = fila_total_dom[recaudo_col_dom].values[0]
    else:
        total_nacional_domicilio = dataset['Recaudo_Domicilio'].sum()
    return total_nacional_domicilio


# ── Excluded departments ───────────────────────────────────────────────────────


def isolate_excluded_departments(ml_dataset):
    """Separa departamentos con regímenes especiales y conserva los 26 departamentos del modelo.

    Desde la Corrida 12 también sale Guaviare (EXCLUDED_SIN_RECAUDO).

    Extrae los registros correspondientes al grupo Sur-Oriente (Amazonas, Arauca,
    Guainía, Guaviare, Putumayo, Vaupés, Vichada) y al archipiélago de San Andrés,
    guardándolos en archivos CSV independientes en la carpeta de datos procesados.
    El dataset resultante contiene exclusivamente los 27 departamentos del modelo.

    Args:
        ml_dataset (pd.DataFrame): Dataset completo con columna `Depto_Clean`.

    Returns:
        pd.DataFrame: Dataset filtrado que incluye únicamente los 27 departamentos del modelo.
    """
    excluded_sur = ml_dataset[ml_dataset['Depto_Clean'].isin(EXCLUDED_SUR_ORIENTE)].copy()
    excluded_islas = ml_dataset[ml_dataset['Depto_Clean'].isin(EXCLUDED_ISLAS)].copy()
    excluded_sin_recaudo = ml_dataset[ml_dataset['Depto_Clean'].isin(EXCLUDED_SIN_RECAUDO)].copy()

    os.makedirs(PROCESSED_DIR, exist_ok=True)
    excluded_sur.to_csv(PROCESSED_DIR / 'excluded_grupo_sur_oriente.csv', index=False)
    excluded_islas.to_csv(PROCESSED_DIR / 'excluded_san_andres.csv', index=False)
    # Corrida 12: Guaviare (sin recaudo por domicilio ni inversión programada 2027)
    excluded_sin_recaudo.to_csv(PROCESSED_DIR / 'excluded_sin_recaudo.csv', index=False)

    ml_dataset = ml_dataset[~ml_dataset['Depto_Clean'].isin(
        EXCLUDED_SUR_ORIENTE + EXCLUDED_ISLAS + EXCLUDED_SIN_RECAUDO)].copy()
    return ml_dataset
