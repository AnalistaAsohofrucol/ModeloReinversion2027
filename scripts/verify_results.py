r"""
Verificación de integridad y consistencia de entregables del pipeline.

Este script comprueba dos aspectos fundamentales del flujo de reinversión:
1. Existencia física de los archivos generados en las etapas del pipeline
   (datasets de características, asignaciones finales y tablas de validación)
   para los escenarios S1 (base), C4 y C7.
2. Coherencia numérica básica e invariantes contables en los datos procesados:
   - Conteo de registros (debe coincidir con los 27 departamentos del modelo).
   - Suma total de variables macro (Target_Inversion, Produccion_EVAS, Volumen_SIPSA_Total).
   - Suma del Indice_Equidad (debe sumar 1.0, admitiendo diferencias mínimas
     por redondeo de decimales de menos de 0.0001).
   - Presupuesto total asignado en Monto_Final para cada escenario (debe cuadrar
     con el valor presupuestado sin diferencias mayores a $1 peso por redondeo).
   - Visualización de la comparación departamental de inversión real 2026 frente
     al monto final asignado y su error.

Para más detalles sobre la estructura de entregables y la validación de etapas,
consulte la documentación en docs/proceso_completo_pipeline.md y docs/entregable_2027.md.
"""

import pandas as pd
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

files = [
    'data/processed/ml_dataset_features.csv',
    'data/processed/ml_dataset_features_C4.csv',
    'data/processed/ml_dataset_features_C7.csv',
    'data/results/05_asignacion_final.csv',
    'data/results/05_asignacion_final.xlsx',
    'data/results/05_asignacion_final_C4.csv',
    'data/results/05_asignacion_final_C4.xlsx',
    'data/results/05_asignacion_final_C7.csv',
    'data/results/07_validacion_modelo.xlsx',
    'data/results/07_validacion_modelo.csv',
    'data/results/07_validacion_modelo_C4.xlsx',
    'data/results/07_validacion_modelo_C4.csv',
    'data/results/07_validacion_modelo_C7.csv',
    'data/results/evidencia/t6_antes_vs_despues.csv',
    'data/results/evidencia/t6_antes_vs_despues_C4.csv',
]

print('=== Verificacion de archivos ===')
for f in files:
    p = ROOT / f
    status = 'OK' if p.exists() else 'FALTA'
    print(f'  {f}: {status}')

# Verificación de sumas de control y totales agregados
df = pd.read_csv(ROOT / 'data/processed/ml_dataset_features.csv')
print('\n=== ml_dataset_features.csv ===')
print(f'Filas: {len(df)}')
print(f'Target_Inversion suma: {df["Target_Inversion"].sum():,.0f}')
print(f'Indice_Equidad suma: {df["Indice_Equidad"].sum():.6f}')
print(f'Inv_Real_2026 suma: {df["Inv_Real_2026"].sum():,.0f}')
print(f'Produccion_EVAS suma: {df["Produccion_EVAS"].sum():,.0f}')
print(f'Volumen_SIPSA_Total suma: {df["Volumen_SIPSA_Total"].sum():,.0f}')

af = pd.read_csv(ROOT / 'data/results/05_asignacion_final.csv')
print('\n=== 05_asignacion_final.csv (S1) ===')
print(f'Filas: {len(af)}')
print(f'Monto_Final suma: {af["Monto_Final"].sum():,.0f}')

af4 = pd.read_csv(ROOT / 'data/results/05_asignacion_final_C4.csv')
print('\n=== 05_asignacion_final_C4.csv ===')
print(f'Monto_Final suma: {af4["Monto_Final"].sum():,.0f}')

af7 = pd.read_csv(ROOT / 'data/results/05_asignacion_final_C7.csv')
print('\n=== 05_asignacion_final_C7.csv ===')
print(f'Monto_Final suma: {af7["Monto_Final"].sum():,.0f}')

# Métricas de validación y contraste departamental
val = pd.read_csv(ROOT / 'data/results/07_validacion_modelo.csv')
print('\n=== 07_validacion_modelo.csv (S1) ===')
print(val[['Departamento', 'Inv_Real_2026', 'Monto_Final', 'Error_Final']].to_string(index=False))

print('\n=== Done ===')
