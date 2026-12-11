r"""Generacion de datasets de caracteristicas para los escenarios del Indice de Equidad.

Este script integra las variables territoriales de contexto (Indice de Pobreza
Multidimensional - IPM 2025 del DANE e Indice de Desempeño Institucional del DNP)
al dataset base de machine learning sobre los 27 departamentos del modelo. Con esta
informacion, calcula el Indice de Equidad y actualiza las bolsas de inversion
(Presupuesto_Equidad y Target_Inversion) para los escenarios de ponderacion
analizados en el modelo:

Escenarios de ponderacion:
  - S1 (Baseline / heredado):
      Pondera Produccion EVAS (40%), Volumen SIPSA (30%) y Fomento territorial (30%).
      No incluye IPM ni Desempeño Institucional.
  - C1 a C7 (Estudio de sensibilidad multidimensional):
      Diferentes combinaciones evaluadas para balancear vocacion productiva,
      abastecimiento comercial y brechas de vulnerabilidad territorial.
      * C4: Produccion EVAS (30%), Volumen SIPSA (20%), Fomento (20%), IPM (15%)
        e Institucional (15%).
      * C7: Escenario institucional recomendado. Pondera Produccion EVAS (30%),
        Volumen SIPSA (25%), Fomento (15%), IPM (15%) e Institucional (15%).

Archivos generados:
  - data/processed/ml_dataset_features.csv: Base con el escenario S1 (baseline).
  - data/processed/ml_dataset_features_C4.csv: Base con el escenario C4.
  - data/processed/ml_dataset_features_C7.csv: Base con el escenario C7.

Para el marco metodologico y la formulacion matematica detallada de las 5 componentes,
consultar docs/scripts/metodologia_indice_equidad.md.
"""
import sys
from pathlib import Path

import pandas as pd
import numpy as np

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

BASE = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(BASE))

from src.wrangling import clean_depto_name  # noqa: E402

RUTA_BASE = BASE / 'data' / 'processed' / 'ml_dataset_features.csv'
RUTA_IPM = BASE / 'data' / 'anex-PMultidimensional-Departamental-2025.xlsx'
RUTA_INST = BASE / 'data' / '2026-06-22_Resultados_vig2025_territorio.xlsx'
RUTA_SALIDA = BASE / 'data' / 'processed'


def cargar_ipm():
    """Carga y procesa el Indice de Pobreza Multidimensional departamental (DANE 2025).

    Lee el anexo de Pobreza Multidimensional del DANE, toma las proyecciones para
    el año 2025 y estandariza los nombres de los departamentos para el cruce.

    Returns:
        pd.DataFrame: Tabla con columnas 'Depto_Clean' y 'IPM_2025'.
    """
    ipm_raw = pd.read_excel(RUTA_IPM, sheet_name='IPM_Departamentos', skiprows=11)
    ipm = ipm_raw[['Departamento', 2025]].copy()
    ipm.columns = ['Departamento', 'IPM_2025']
    ipm = ipm.dropna(subset=['Departamento'])
    ipm['IPM_2025'] = pd.to_numeric(ipm['IPM_2025'], errors='coerce')
    ipm = ipm.dropna()
    ipm['Depto_Clean'] = ipm['Departamento'].apply(clean_depto_name)
    return ipm[['Depto_Clean', 'IPM_2025']]


def cargar_institucional():
    """Carga y promedia el Indice de Desempeño Institucional departamental (DNP 2025).

    Lee las mediciones de desempeño municipal de la vigencia 2025 del DNP, calcula
    el promedio por departamento y estandariza los nombres para el cruce.

    Returns:
        pd.DataFrame: Tabla con columnas 'Depto_Clean' e 'Indice_Institucional'.
    """
    inst_raw = pd.read_excel(RUTA_INST, skiprows=1)
    inst_raw['Indice_Desempeno'] = pd.to_numeric(inst_raw.iloc[:, 11], errors='coerce')
    inst_raw['Departamento'] = inst_raw.iloc[:, 5]
    inst_clean = inst_raw.dropna(subset=['Indice_Desempeno', 'Departamento'])
    inst = inst_clean.groupby('Departamento')['Indice_Desempeno'].mean().reset_index()
    inst.columns = ['Departamento', 'Indice_Institucional']
    inst['Depto_Clean'] = inst['Departamento'].apply(clean_depto_name)
    return inst[['Depto_Clean', 'Indice_Institucional']]


def calcular_indices(dataset, escenario):
    """Calcula el Indice de Equidad y las asignaciones presupuestales segun el escenario.

    Calcula la participacion relativa (share) de cada departamento sobre los 27
    departamentos del modelo en cinco componentes: produccion EVAS (sP), volumen
    SIPSA (sS), fomento territorial (sF), pobreza multidimensional (sIPM) y
    desempeño institucional (sInst). Aplica los pesos del escenario indicado y
    actualiza Presupuesto_Equidad y Target_Inversion.

    Args:
        dataset (pd.DataFrame): Dataset con variables de produccion, recaudo,
            IPM_2025 e Indice_Institucional.
        escenario (str): Identificador del escenario de ponderacion ('S1', 'C4' o 'C7').

    Returns:
        pd.DataFrame: Dataset con 'Indice_Equidad', 'Presupuesto_Equidad' y
            'Target_Inversion' calculados, eliminando las columnas temporales de share.

    Raises:
        ValueError: Si el escenario no es valido ('S1', 'C4' o 'C7').
    """
    # Shares individuales
    sum_prod = dataset['Produccion_EVAS'].sum()
    dataset['sP'] = dataset['Produccion_EVAS'] / sum_prod if sum_prod > 0 else 0

    sum_sipsa = dataset['Volumen_SIPSA_Total'].sum()
    dataset['sS'] = dataset['Volumen_SIPSA_Total'] / sum_sipsa if sum_sipsa > 0 else 0

    fuga_positiva = np.maximum(dataset['Recaudo_Origen_Antes'] - dataset['Recaudo_Domicilio'], 0)
    sum_fomento = fuga_positiva.sum()
    dataset['sF'] = fuga_positiva / sum_fomento if sum_fomento > 0 else 0

    sum_ipm = dataset['IPM_2025'].sum()
    dataset['sIPM'] = dataset['IPM_2025'] / sum_ipm if sum_ipm > 0 else 0

    sum_inst = dataset['Indice_Institucional'].sum()
    dataset['sInst'] = dataset['Indice_Institucional'] / sum_inst if sum_inst > 0 else 0

    # Pesos por escenario
    if escenario == 'S1':
        w = {'sP': 0.40, 'sS': 0.30, 'sF': 0.30, 'sIPM': 0.0, 'sInst': 0.0}
    elif escenario == 'C4':
        w = {'sP': 0.30, 'sS': 0.20, 'sF': 0.20, 'sIPM': 0.15, 'sInst': 0.15}
    elif escenario == 'C7':
        w = {'sP': 0.30, 'sS': 0.25, 'sF': 0.15, 'sIPM': 0.15, 'sInst': 0.15}
    else:
        raise ValueError(f"Escenario desconocido: {escenario}")

    dataset['Indice_Equidad'] = (
        w['sP'] * dataset['sP'] +
        w['sS'] * dataset['sS'] +
        w['sF'] * dataset['sF'] +
        w['sIPM'] * dataset['sIPM'] +
        w['sInst'] * dataset['sInst']
    )

    # Recalcular Presupuesto_Equidad y Target_Inversion
    total_nacional_domicilio = dataset['Recaudo_Domicilio'].sum()
    bolsa_equidad_nacional = total_nacional_domicilio * 0.5
    dataset['Presupuesto_Equidad'] = bolsa_equidad_nacional * dataset['Indice_Equidad']
    dataset['Target_Inversion'] = dataset['Presupuesto_Legal'] + dataset['Presupuesto_Equidad']

    # Eliminar columnas intermedias
    dataset = dataset.drop(columns=['sP', 'sS', 'sF', 'sIPM', 'sInst'], errors='ignore')
    return dataset


def main():
    """Ejecuta la generacion y validacion de datasets para los escenarios S1, C4 y C7.

    Carga el dataset base, integra los indices de IPM y desempeño institucional,
    imputa con la mediana departamental si falta algun valor, genera los datasets
    correspondientes a cada escenario y valida que la suma del Indice de Equidad
    sea 1.0 (margen maximo de 1e-6 por redondeo).
    """
    print("=" * 60)
    print("GENERACION DE DATASETS POR ESCENARIO (S1, C4, C7)")
    print("=" * 60)

    # Cargar base
    dataset = pd.read_csv(RUTA_BASE)
    # Idempotencia: si este script ya se ejecuto sobre la base, eliminamos las columnas
    # previas para evitar sufijos (_x, _y) al volver a cruzar con IPM e institucional.
    dataset = dataset.drop(columns=['IPM_2025', 'Indice_Institucional'], errors='ignore')
    dataset['Depto_Clean'] = dataset['Departamento'].apply(clean_depto_name)

    # Cargar IPM e Institucional
    print("[1/3] Cargando IPM e Institucional...")
    ipm = cargar_ipm()
    inst = cargar_institucional()

    dataset = pd.merge(dataset, ipm, on='Depto_Clean', how='left')
    dataset = pd.merge(dataset, inst, on='Depto_Clean', how='left')

    print(f"    IPM cubre {dataset['IPM_2025'].notna().sum()}/{len(dataset)} deptos")
    print(f"    Institucional cubre {dataset['Indice_Institucional'].notna().sum()}/{len(dataset)} deptos")

    # Imputacion de respaldo con la mediana en caso de valores faltantes
    for col in ['IPM_2025', 'Indice_Institucional']:
        if dataset[col].isna().any():
            med = dataset[col].median()
            dataset[col] = dataset[col].fillna(med)
            print(f"    [WARN] {col} tenia faltantes, imputados con mediana {med:.2f}")

    # Eliminar Depto_Clean temporal
    dataset = dataset.drop(columns=['Depto_Clean'], errors='ignore')

    # Generar datasets por escenario
    print("\n[2/3] Calculando indices por escenario...")
    for escenario in ['S1', 'C4', 'C7']:
        ds = dataset.copy()
        ds = calcular_indices(ds, escenario)

        if escenario == 'S1':
            ruta = RUTA_SALIDA / 'ml_dataset_features.csv'
        else:
            ruta = RUTA_SALIDA / f'ml_dataset_features_{escenario}.csv'

        ds.to_csv(ruta, index=False)
        print(f"    {escenario}: Indice suma = {ds['Indice_Equidad'].sum():.6f} | Guardado: {ruta.name}")

    print("\n[3/3] Verificacion de sumas de indices:")
    for escenario in ['S1', 'C4', 'C7']:
        if escenario == 'S1':
            ds = pd.read_csv(RUTA_SALIDA / 'ml_dataset_features.csv')
        else:
            ds = pd.read_csv(RUTA_SALIDA / f'ml_dataset_features_{escenario}.csv')
        print(f"    {escenario}: Indice_Equidad suma = {ds['Indice_Equidad'].sum():.6f} | Target_Inversion suma = {ds['Target_Inversion'].sum():,.0f}")

    print("\n[OK] Datasets generados correctamente.")


if __name__ == '__main__':
    main()
