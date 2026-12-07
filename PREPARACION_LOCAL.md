# Preparación local — Modelo de Reinversión 2027

## Qué contiene este paquete
Es una copia de los archivos versionados del repositorio original. Se conserva la estructura y el código original: `src/`, `scripts/`, `tests/`, `docs/`, `results/`, `README.md`, `pyproject.toml` y dependencias.

## Importante sobre las fuentes
El ZIP original de GitHub NO incluye `data/` porque esa carpeta está excluida por `.gitignore`. Por eso este paquete crea `data/` vacía. No inventamos ni reemplazamos insumos.

Si ya tienes una carpeta `Fuentes` dentro de esta carpeta del proyecto, copia su CONTENIDO (no la carpeta Fuentes como subcarpeta) a `data`, conservando los nombres originales. En PowerShell, desde la raíz del proyecto:

```powershell
Copy-Item ".\Fuentes\*" ".\data\" -Recurse
```

Antes de ejecutar, verifica que los archivos esperados existan. Los nombres principales definidos en `src/config.py` incluyen:
- `Toneladas abastecidas por departamento de origen (2018–2026).csv`
- `RECAUDO_DOMICILIO_2021_2026.xlsx`
- `RECAUDO_ORIGEN_2021_2026.xlsx`
- `Resumen_Inversion_2017_2026.xlsx`
- `Control_modelo_2026.xlsx`
- `Data_Parametros_2027.xlsx`
- `Area_Produccion_2019-2027.xlsx`
- `Proyeccion_recaudo_domicilio_GS_C_2027.xlsx`

El script `scripts/analisis_gs_2027.py` también requiere `Proyeccion CFH 2027.xlsx` y la evidencia `data/results/evidencia/t5_asignacion_final_modelo.csv`. Otros pasos pueden requerir insumos adicionales; confirme el inventario completo contra `src/config.py` y los scripts antes de correr.

## Entorno de Python
Se recomienda Python 3.10 a 3.13. Desde PowerShell, en la raíz del proyecto:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

Si PowerShell bloquea la activación, puede usarse:
```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Orden de ejecución documentado en el repositorio
El README original establece:

```powershell
python scripts/regenerate_ml_dataset.py
python scripts/generar_datasets_escenarios.py
python scripts/run_pipeline.py --escenario C7
```

Después, las verificaciones documentadas son:
```powershell
python scripts/verify_results.py
python scripts/contraste_2026.py
```

No ejecutar aún hasta confirmar que `Fuentes` contiene todos los insumos requeridos. Respalde los resultados existentes antes de correr, porque el pipeline puede escribir o reemplazar archivos en `data/processed/` y `data/results/`.

## Para el análisis GS independiente
El archivo correcto del repositorio es `scripts/analisis_gs_2027.py` (no una copia suelta en la raíz). Se ejecuta desde la raíz:
```powershell
python scripts/analisis_gs_2027.py
```
Pero requiere las fuentes GS y la evidencia T5 indicada arriba.

## Advertencia de integridad
Este paquete conserva el código original del ZIP de GitHub. No se ha certificado todavía que pueda ejecutarse en tu equipo, porque faltan por verificar los archivos reales de `Fuentes`, las versiones locales de Python y las dependencias instaladas. No presentes una nueva corrida como reproducida hasta completar las pruebas.
