#!/usr/bin/env python
r"""
Regenera el dataset de entrada para Machine Learning (ml_dataset_features.csv).

Este script procesa los datos crudos de recaudo y volumen (SIPSA, domicilio y origen),
integra las proyecciones actualizadas de recaudo 2027 (como la Variante C de Gran Superficie
y SIPSA) y el resumen de inversión histórica. Finalmente, filtra los registros para
conservar únicamente los 27 departamentos del modelo.

Para detalles sobre las metodologías de proyección y cálculo de variables,
consulte la documentación en docs/scripts/metodologia_variante_c_gs_sipsa.md y
docs/scripts/metodologia_proyeccion_origen.md.

Archivos generados:
    - data/processed/domicilio_split.csv: Recaudo consolidado por departamento de domicilio.
    - data/processed/origen_split.csv: Desglose estructural de recaudo por departamento de origen.
    - data/processed/ml_dataset_features.csv: Matriz de variables para los modelos predictivos.

Uso:
    python scripts/regenerate_ml_dataset.py
"""
import pandas as pd
import numpy as np
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from src.config import SIPSA_PATH, DOMICILIO_PATH, ORIGEN_PATH, PROCESSED_DIR
from src.data_loader import load_data, load_projections, load_resumen_inversion
from src.wrangling import clean_depto_name, structural_split, build_ml_dataset, isolate_excluded_departments


def build_domicilio_split(domicilio_df):
    r"""
    Consolida el recaudo por departamento de domicilio desde la hoja 2026.

    Filtra las filas de concepto departamental, estandariza los nombres de los
    departamentos y suma el recaudo correspondiente a cada uno.

    Args:
        domicilio_df (pd.DataFrame): Datos crudos cargados de la hoja '2026' del
            archivo de recaudo por domicilio. Debe contener la columna 'CONCEPTO'
            y el valor de recaudo en la segunda columna.

    Returns:
        pd.DataFrame: Tabla con columnas 'Depto_Clean' y 'Recaudo_Domicilio',
            agrupada por departamento y sin registros vacíos.
    """
    # La segunda columna (índice 1) contiene el valor de recaudo según la estructura de la hoja
    recaudo_col = domicilio_df.columns[1]

    mask = (
        domicilio_df['CONCEPTO']
        .astype(str)
        .str.strip()
        .str.upper()
        .str.startswith('DEPARTAMENTO - ')
    )
    dept_rows = domicilio_df[mask].copy()

    dept_rows['Depto_Clean'] = dept_rows['CONCEPTO'].apply(clean_depto_name)
    dept_rows[recaudo_col] = pd.to_numeric(dept_rows[recaudo_col], errors='coerce').fillna(0)

    domicilio_split = (
        dept_rows.groupby('Depto_Clean')[recaudo_col]
        .sum()
        .reset_index()
        .rename(columns={recaudo_col: 'Recaudo_Domicilio'})
    )

    domicilio_split = domicilio_split[domicilio_split['Depto_Clean'] != ''].copy()

    print(f"    Domicilio split: {len(domicilio_split)} departamentos")
    return domicilio_split


def main():
    r"""
    Ejecuta el flujo completo de regeneración del dataset de Machine Learning.

    Carga las fuentes de datos primarias, calcula las divisiones de recaudo
    (domicilio y origen), incorpora las proyecciones 2027, restringe los datos
    a los 27 departamentos del modelo y guarda el archivo procesado final
    junto con sus métricas de control.
    """
    print("=" * 60)
    print("REGENERANDO ml_dataset_features.csv")
    print("=" * 60)

    print("\n[1/4] Cargando datos fuente...")
    sipsa_df, domicilio_df, origen_df = load_data()

    print("\n[2/4] Construyendo domicilio_split desde hoja '2026'...")
    domicilio_split = build_domicilio_split(domicilio_df)
    domicilio_split.to_csv(PROCESSED_DIR / 'domicilio_split.csv', index=False)
    print(f"    Guardado: data/processed/domicilio_split.csv")

    print("\n[3/4] Aplicando structural_split a origen...")
    origen_split = structural_split(origen_df)
    origen_split.to_csv(PROCESSED_DIR / 'origen_split.csv', index=False)
    print(f"    Guardado: data/processed/origen_split.csv")

    print("\n[4/4] Cargando proyecciones 2027 y resumen PNFH...")
    projections = load_projections()
    resumen = load_resumen_inversion()

    print("\n[5/5] Ejecutando build_ml_dataset...")
    ml_dataset = build_ml_dataset(
        sipsa_df=sipsa_df,
        domicilio_df=domicilio_df,
        origen_split=origen_split,
        domicilio_split=domicilio_split,
        projections=projections,
        resumen=resumen,
    )

    # Restringe la tabla a los 27 departamentos del modelo
    print("\n    Aplicando isolate_excluded_departments...")
    ml_dataset = isolate_excluded_departments(ml_dataset)

    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    out_path = PROCESSED_DIR / 'ml_dataset_features.csv'
    ml_dataset.to_csv(out_path, index=False)
    print(f"\n[OK] Dataset guardado: {out_path}")
    print(f"     Filas: {len(ml_dataset)} | Columnas: {len(ml_dataset.columns)}")
    print(f"     Departamentos: {sorted(ml_dataset['Depto_Clean'].unique())}")

    print("\n--- Métricas clave del dataset ---")
    print(f"Total Produccion_EVAS: {ml_dataset['Produccion_EVAS'].sum():,.0f}")
    print(f"Total Volumen_SIPSA_Total: {ml_dataset['Volumen_SIPSA_Total'].sum():,.0f}")
    print(f"Total Recaudo_Domicilio: {ml_dataset['Recaudo_Domicilio'].sum():,.0f}")
    print(f"Total Recaudo_Origen_Antes: {ml_dataset['Recaudo_Origen_Antes'].sum():,.0f}")
    print(f"Total Target_Inversion: {ml_dataset['Target_Inversion'].sum():,.0f}")
    print(f"Total Inv_Real_2026: {ml_dataset['Inv_Real_2026'].sum():,.0f}")
    print(f"Suma Indice_Equidad: {ml_dataset['Indice_Equidad'].sum():.6f}")


if __name__ == '__main__':
    main()
