r"""Módulo de ingesta y carga de fuentes primarias del modelo de inversión.

Centraliza la lectura, normalización y validación de los datos requeridos por
el pipeline para los 27 departamentos del modelo. Integra:
  - Series históricas de recaudo parafiscal por origen y por domicilio fiscal
    (2021-2026) y sus proyecciones a 2027.
  - Abastecimiento comercial mayorista del SIPSA (toneladas por departamento
    de origen y grupos de frutas y hortalizas).
  - Evaluaciones agropecuarias municipales (EVAS) proyectadas mediante
    Holt-Winters (producción en toneladas y área cosechada en hectáreas a 2027).
  - Histórico de ejecución del PNFH (productores atendidos e inversión aprobada).
  - Fuentes de política pública complementarias: pobreza multidimensional
    (IPM 2025 del DANE) e Índice de Desempeño Institucional del DNP.

Para la formulación matemática de las proyecciones y la corrección de flujos
entre domicilio y origen, consultar la documentación técnica en `docs/scripts/`.
"""

import unicodedata

import pandas as pd
from src.config import (
    SIPSA_PATH, DOMICILIO_PATH, ORIGEN_PATH, RESUMEN_INVERSION_PATH,
    AREA_PROD_HW_PATH,
    PROYECCION_DOMICILIO_PATH,
    PROYECCION_ORIGEN_FRUTAS_PATH, PROYECCION_ORIGEN_HORTALIZAS_PATH, PROYECCION_ORIGEN_PATH,
)
from src.wrangling import clean_depto_name


def load_data():
    """Carga los tres conjuntos de datos base de recaudo y abastecimiento comercial.

    Lee el histórico de abastecimiento mayorista de SIPSA (normalizando los grupos
    de frutas y hortalizas y descartando registros sin departamento de origen),
    así como las series de recaudo por domicilio y por origen para 2026.

    Returns:
        tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]: Tupla compuesta por:
            - sipsa_df: Registros de abastecimiento mayorista de SIPSA depurados.
            - domicilio_df: Datos de recaudo por domicilio fiscal para 2026.
            - origen_df: Datos proyectados de recaudo por origen para 2026.
    """
    print("[1/5] Cargando Datasets...")

    sipsa_df = pd.read_csv(SIPSA_PATH)
    # Normalizar columna de grupo para compatibilidad con wrangling.py
    if 'Grupo' in sipsa_df.columns and 'Grupo Ajustado' not in sipsa_df.columns:
        sipsa_df = sipsa_df.rename(columns={'Grupo': 'Grupo Ajustado'})
    # El archivo SIPSA clasifica el plátano por separado; se unifica dentro
    # del grupo FRUTA para mantener los dos grupos base (frutas frente a verduras y hortalizas).
    sipsa_df['Grupo Ajustado'] = sipsa_df['Grupo Ajustado'].replace({'PLÁTANO': 'FRUTA'})
    # Omitir registros sin departamento de origen conocido (valores n.a., vacíos o no definidos)
    depto_sin_definir = sipsa_df['Departamento Origen'].astype(str).str.strip().str.lower().isin([
        'n.a.', 'n.a', 'na', 'no definido', 'n:d', 'n:d.', 'nan', ''
    ])
    if depto_sin_definir.any():
        n_omitidos = int(depto_sin_definir.sum())
        sipsa_df = sipsa_df[~depto_sin_definir].copy()
        print(f"    SIPSA: omitidos {n_omitidos} registros sin departamento definido")
    domicilio_df = pd.read_excel(DOMICILIO_PATH, sheet_name='2026')
    origen_df = pd.read_excel(ORIGEN_PATH, sheet_name='Proyección RecaudoOrigen2026')

    return sipsa_df, domicilio_df, origen_df


def load_hw_projections():
    """Carga las proyecciones 2027 de producción y área cosechada basadas en Holt-Winters.

    Lee las seis hojas de series agrícolas (2019-2027) desde el archivo de
    evaluaciones agropecuarias (EVAS) y extrae las proyecciones correspondientes
    al año 2027 para cada departamento.

    Returns:
        dict[str, pd.DataFrame]: Diccionario con DataFrames de dos columnas
            ('Departamento' y el valor proyectado) para cada serie:
            - 'produccion': Producción total proyectada a 2027 (toneladas).
            - 'produccion_frutas': Producción de frutas proyectada a 2027.
            - 'produccion_hortalizas': Producción de hortalizas proyectada a 2027.
            - 'area': Área cosechada total proyectada a 2027 (hectáreas).
            - 'area_frutas': Área de frutas proyectada a 2027.
            - 'area_hortalizas': Área de hortalizas proyectada a 2027.

    Raises:
        ValueError: Si en alguna de las hojas no se encuentra una columna
            asociada al año 2027.
    """
    print("    -> Leyendo proyecciones HW desde Area_Produccion_2019-2027.xlsx...")

    SHEETS_MAP = {
        'produccion':          ('Produccion_total',     'Produccion_2027'),
        'produccion_frutas':   ('Produccion_frutas',    'Produccion_Frutas_2027'),
        'produccion_hortalizas': ('Produccion_hortalizas', 'Produccion_Hortalizas_2027'),
        'area':                ('Area_total',           'Area_2027'),
        'area_frutas':         ('Area_frutas',          'Area_Frutas_2027'),
        'area_hortalizas':     ('Area_hortalizas',      'Area_Hortalizas_2027'),
    }

    projections = {}
    for key, (sheet, col_2027_name) in SHEETS_MAP.items():
        df = pd.read_excel(AREA_PROD_HW_PATH, sheet_name=sheet)

        # Omitir fila de total nacional
        df = df[~df['Departamento'].astype(str).str.contains('Total', case=False, na=False)].copy()

        # Las columnas de año en las hojas de área pueden venir como números flotantes (ej. 2027.0)
        year_cols = [c for c in df.columns if c != 'Departamento']
        col_2027 = None
        for c in year_cols:
            try:
                if abs(float(c) - 2027) < 0.1:
                    col_2027 = c
                    break
            except (ValueError, TypeError):
                if '2027' in str(c):
                    col_2027 = c
                    break

        if col_2027 is None:
            raise ValueError(
                f"No se encontró columna 2027 en sheet '{sheet}' de {AREA_PROD_HW_PATH.name}. "
                f"Columnas disponibles: {year_cols}"
            )

        result = df[['Departamento', col_2027]].copy()
        result.rename(columns={col_2027: col_2027_name}, inplace=True)

        # Asegurar tipo numérico y rellenar nulos con cero
        result[col_2027_name] = pd.to_numeric(result[col_2027_name], errors='coerce').fillna(0)
        projections[key] = result

    return projections


def load_projections():
    """Consolida todas las proyecciones para el año 2027 utilizadas por el modelo.

    Reúne las estimaciones de producción y área cosechada (modeladas vía Holt-Winters),
    la proyección de recaudo por domicilio fiscal (con corrección geográfica)
    y las proyecciones de recaudo por origen (total, frutas y hortalizas).

    Returns:
        dict[str, pd.DataFrame]: Diccionario con las proyecciones a 2027:
            - 'produccion': Producción total (toneladas).
            - 'produccion_frutas': Producción de frutas (toneladas).
            - 'produccion_hortalizas': Producción de hortalizas (toneladas).
            - 'area': Área cosechada total (hectáreas).
            - 'area_frutas': Área cosechada de frutas (hectáreas).
            - 'area_hortalizas': Área cosechada de hortalizas (hectáreas).
            - 'domicilio': Recaudo proyectado por domicilio departamental.
            - 'origen': Recaudo proyectado total por origen de la producción.
            - 'origen_frutas': Recaudo proyectado por origen en frutas.
            - 'origen_hortalizas': Recaudo proyectado por origen en hortalizas.
    """
    print("  -> Cargando proyecciones 2027...")

    projections = {}

    # ── Producción y Área desde Holt-Winters (Area_Produccion_2019-2027.xlsx) ──
    hw = load_hw_projections()
    projections.update(hw)

    # Domicilio 2027
    projections['domicilio'] = _load_domicilio_projection()

    # Origen 2027
    projections['origen'] = pd.read_csv(PROYECCION_ORIGEN_PATH)
    projections['origen_frutas'] = pd.read_csv(PROYECCION_ORIGEN_FRUTAS_PATH)
    projections['origen_hortalizas'] = pd.read_csv(PROYECCION_ORIGEN_HORTALIZAS_PATH)

    return projections


def _load_domicilio_projection():
    """Carga y estandariza la proyección de recaudo por domicilio fiscal para 2027.

    Lee el archivo de proyección domiciliaria (estructura simple de dos columnas:
    departamento o subregión y monto proyectado), excluye totales nacionales,
    unifica subregiones como Urabá dentro de Antioquia y consolida Bogotá
    bajo su forma canónica.

    Returns:
        pd.DataFrame: DataFrame con las columnas 'Depto_Clean' y
            'Recaudo_Domicilio_2027' agrupado a nivel departamental.

    Raises:
        ValueError: Si el archivo no contiene las columnas esperadas de
            departamento/subregión o recaudo proyectado.
    """
    raw = pd.read_excel(PROYECCION_DOMICILIO_PATH)

    dept_cols = [c for c in raw.columns if 'DEPARTAMENTO' in str(c).upper()
                 or 'SUBREGIÓN' in str(c).upper() or 'SUBREGION' in str(c).upper()]
    val_cols = [c for c in raw.columns if 'RECAUDO' in str(c).upper()
                and 'PROYECTADO' in str(c).upper()]

    if not dept_cols or not val_cols:
        raise ValueError(f"No se encontraron columnas esperadas en {PROYECCION_DOMICILIO_PATH}. "
                         f"Columnas disponibles: {list(raw.columns)}")

    dept_col = dept_cols[0]
    val_col = val_cols[0]

    # Omitir fila de total y montos vacíos o menores o iguales a cero
    df = raw[~raw[dept_col].astype(str).str.contains('TOTAL', case=False, na=False)].copy()
    df = df[df[val_col].notna() & (df[val_col] > 0)]

    # Estandarizar nombres de departamentos y consolidar sumas duplicadas
    df['Depto_Clean'] = df[dept_col].apply(_normalize_domicilio_depto)
    df = df.groupby('Depto_Clean')[val_col].sum().reset_index()
    df.rename(columns={val_col: 'Recaudo_Domicilio_2027'}, inplace=True)

    print(f"    Domicilio 2027: {len(df)} departamentos cargados")
    return df


def _normalize_domicilio_depto(name):
    """Normaliza los nombres de departamentos y subregiones en la proyección de domicilio.

    Convierte variantes textuales a nombres canónicos limpios. En particular,
    las referencias a 'BOGOTÁ D.C.' se estandarizan a 'BOGOTA' y la subregión
    'URABÁ' se asigna directamente a 'ANTIOQUIA'. Para los demás casos se
    aplica la limpieza general de tildes y caracteres especiales.

    Args:
        name (str | object): Nombre original del departamento o subregión.

    Returns:
        str: Nombre canónico normalizado compatible con los 27 departamentos del modelo.
    """
    t = str(name).upper().strip()
    # Casos especiales de subregión o distrito capital
    if 'BOGOTA' in t:
        return 'BOGOTA'
    if 'URABA' in t:
        return 'ANTIOQUIA'
    # Limpieza estándar de acentos y caracteres
    return clean_depto_name(t)


def _norm_colname(s):
    """Elimina acentos y convierte a mayúsculas un nombre de columna.

    Args:
        s (str | object): Nombre original de la columna.

    Returns:
        str | object: Cadena normalizada sin tildes y en mayúsculas, o el
            valor original si no es de tipo string.
    """
    if not isinstance(s, str):
        return s
    nfkd = unicodedata.normalize('NFKD', s)
    return ''.join(c for c in nfkd if not unicodedata.combining(c)).upper().strip()


def load_resumen_inversion():
    """Carga los antecedentes históricos de inversión y productores atendidos del PNFH.

    Lee el archivo 'Resumen_Inversion_2017_2026.xlsx' procesando dos hojas:
    'Resumen_2017_2026' con los totales nacionales anuales de inversión y
    productores, y 'Productores_departamento' con la serie departamental,
    transformándola de formato ancho a formato largo.

    Returns:
        dict[str, pd.DataFrame | float]: Diccionario con las siguientes claves:
            - 'productores_por_depto' (pd.DataFrame): Datos en formato largo con
              columnas ['Depto_Clean', 'Anio', 'Productores_Atendidos'].
            - 'total_aprobado_nacional_2026' (float): Inversión total aprobada a nivel
              nacional para 2026 (en pesos colombianos COP), útil como referencia
              de escala presupuestal.
            - 'nacional_por_anio' (pd.DataFrame): Serie histórica nacional con
              columnas ['Anio', 'Productores_Atendidos', 'Total_Aprobado'].
    """
    print("    -> Leyendo Resumen_Inversion_2017_2026.xlsx (historicos PNFH)...")

    # ── Hoja de totales nacionales por año ──────────────────────────────
    rs = pd.read_excel(RESUMEN_INVERSION_PATH, sheet_name='Resumen_2017_2026')

    col_map = {}
    for c in rs.columns:
        n = _norm_colname(c)
        if isinstance(n, str) and n == 'ANO':
            col_map[c] = 'Anio'
        elif isinstance(n, str) and 'PRODUCTOR' in n:
            col_map[c] = 'Productores_Atendidos'
        elif isinstance(n, str) and 'TOTAL' in n:
            col_map[c] = 'Total_Aprobado'
    rs = rs.rename(columns=col_map)
    rs['Anio'] = pd.to_numeric(rs['Anio'], errors='coerce')
    rs['Productores_Atendidos'] = pd.to_numeric(rs['Productores_Atendidos'], errors='coerce')
    rs['Total_Aprobado'] = pd.to_numeric(rs['Total_Aprobado'], errors='coerce')
    rs = rs[['Anio', 'Productores_Atendidos', 'Total_Aprobado']]
    rs = rs.dropna(subset=['Anio']).sort_values('Anio').reset_index(drop=True)

    fila_2026 = rs[rs['Anio'] == 2026]
    total_aprobado_2026 = (float(fila_2026['Total_Aprobado'].iloc[0])
                           if not fila_2026.empty else float('nan'))

    # ── Hoja de productores por departamento ─────────────────────────────
    prod = pd.read_excel(RESUMEN_INVERSION_PATH, sheet_name='Productores_departamento')

    def _col_name(c):
        """Devuelve el nombre de la columna en mayúsculas y sin acentos."""
        n = _norm_colname(c)
        return n if isinstance(n, str) else ''

    dept_col = [c for c in prod.columns if 'DEPARTAMENTO' in _col_name(c)][0]
    year_cols = [c for c in prod.columns if c != dept_col]

    def _year_from_col(c):
        """Convierte encabezados de año (ej. '2026*' o '2017.0') a un entero simple."""
        return int(float(str(c).strip().rstrip('*')))

    long_df = prod.melt(id_vars=[dept_col], value_vars=year_cols,
                        var_name='Anio', value_name='Productores_Atendidos')
    # Omitir fila de total nacional y registros sin departamento
    raw_names = long_df[dept_col].astype(str).str.upper().str.strip()
    long_df = long_df[(raw_names != '') & (raw_names != 'NAN') & (~raw_names.str.contains('TOTAL'))].copy()
    long_df['Depto_Clean'] = long_df[dept_col].apply(clean_depto_name)
    long_df = long_df[long_df['Depto_Clean'] != ''].copy()
    long_df['Anio'] = long_df['Anio'].apply(_year_from_col)
    long_df['Productores_Atendidos'] = pd.to_numeric(long_df['Productores_Atendidos'], errors='coerce')
    long_df = long_df[['Depto_Clean', 'Anio', 'Productores_Atendidos']]
    long_df = long_df.sort_values(['Depto_Clean', 'Anio']).reset_index(drop=True)

    print(f"    Resumen PNFH: {len(rs)} anios, {len(long_df['Depto_Clean'].unique())} departamentos, "
          f"total aprobado 2026 = COP ${total_aprobado_2026:,.0f}")
    return {
        'productores_por_depto': long_df,
        'total_aprobado_nacional_2026': total_aprobado_2026,
        'nacional_por_anio': rs,
    }
