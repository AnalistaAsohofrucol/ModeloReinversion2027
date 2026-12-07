# Modelo de Reinversión — Fondo Nacional de Fomento Hortifrutícola

[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue)](https://python.org)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow)](LICENSE)
[![Code style](https://img.shields.io/badge/code%20style-PEP8-black)](https://peps.python.org/pep-0008/)

Modelo de asignación territorial del presupuesto de reinversión 2027 del Fondo
Nacional de Fomento Hortifrutícola (ASOHOFRUCOL). La distribución es una
**cascada de rubros** (fitosanitario fijo → proyectos fijos → PNFH →
otros/alianzas) sobre la bolsa neta **BOLSA_2027 = $45.235.957.632 COP**, donde
el PNFH es la única bolsa flexible y se reparte con **modelos de Machine
Learning sobre un target de share histórico** (participación PNFH 2017-2026),
**piso legal del 50% inviolable** (Ley 118 de 1994, Art. 8; desde 2026-10-14
sobre el recaudo 2027 corregido GS — región de origen, variante C, con el
lado ML sobre la misma corrección) y **sin objetivos
de fomento activos** (todos los departamentos se asignan por piso legal +
equidad; la maquinaria de fomento de la cascada se conserva dormida). El
escenario de índice de equidad de producción es **C7** (producción + SIPSA +
fuga neta + IPM + institucional), adoptado el 2026-09-21 por coherencia de
diseño tras un empate estadístico con C4.

Este README documenta el estado **actual** del pipeline (versión 2: cascada
2027, septiembre 2026). La sección
[Historia: qué había antes y por qué se cambió](#historia-qué-había-antes-y-por-qué-se-cambió)
resume el pipeline anterior y las razones del replanteo.

---

## Quickstart

PowerShell, entorno conda `data_analysis` activado con `python` directo
(nunca `conda run`):

```powershell
$env:PYTHONIOENCODING='utf-8'
conda activate data_analysis

# 1. Regenerar el dataset base desde las fuentes
python scripts/regenerate_ml_dataset.py

# 2. Generar los datasets por escenario (S1 / C4 / C7)
python scripts/generar_datasets_escenarios.py

# 3. Correr el pipeline oficial T1-T6 con el escenario de producción
python scripts/run_pipeline.py --escenario C7
```

Entregables: `data/results/05_asignacion_final.xlsx` (2 hojas:
`Produccion_SIPSA` y `Asignacion_2027`), `data/results/07_validacion_modelo.xlsx`
y la evidencia `t1`–`t6` en `data/results/evidencia/` (con copias sufijadas
`_C7`). QA: `python scripts/verify_results.py` y
`python scripts/contraste_2026.py`.

---

## Problema

El recaudo de la cuota de fomento hortifrutícola se concentra artificialmente en
las ciudades donde las grandes superficies (Éxito, Carulla, Olímpica, etc.) tienen
su sede corporativa (Bogotá, Medellín, Barranquilla). Esto **distorsiona el origen
real** del recaudo: los recursos aparecen como generados donde están las cajas de
las cadenas, no donde se produce. El resultado es que los departamentos
productores ven poco retorno de su esfuerzo agrícola, y la inversión del Fondo
pierde su anclaje territorial.

El problema no es solo de origen del recaudo: el Fondo existe para **fomentar**
el desarrollo hortifrutícola en todo el territorio, y la equidad exige que la
inversión llegue más a donde más se necesita. Hay departamentos y zonas con
vocación productiva real —o potencial— cuyo recaudo relativo es bajo y que hoy
reciben menos recursos de los que su desarrollo requiere. Sin un criterio
explícito de equidad, la reinversión tiende a reforzar la concentración: se sigue
invirtiendo donde ya se recauda, y se posterga el fomento en los territorios que
más lo requieren.

Este proyecto responde a ese problema construyendo un **Modelo de Reinversión**
que el contrato de administración del Fondo obliga a formular y presentar ante la
Junta Directiva para su adopción. La minuta del contrato fija el marco de
cumplimiento, en particular a través del **artículo 8 de la Ley 118 de 1994**:

- **Piso mínimo de reinversión regional (50%)**: al menos la mitad de los
  recursos recaudados en cada región —departamento o zona geográfica del sistema
  de información del Fondo— debe reinvertirse en programas y proyectos que se
  desarrollen en esa misma región de origen. Es una regla mínima que no puede
  disminuirse ni condicionarse a otros factores.
- **Matriz de asignación complementaria (el otro 50%)**: el remanente se asigna
  con una matriz que combina dos objetivos: **(i) equidad territorial**,
  priorizando departamentos con menor recaudo relativo para fomentar zonas de
  vocación incipiente o baja productividad, y **(ii) fortalecimiento
  productivo**, dirigiendo recursos a departamentos de alto recaudo para
  consolidar infraestructura, tecnificación y acceso a mercados. Ambos
  componentes no pueden superar el 100% del recaudo regional, y su ponderación
  debe justificarse técnicamente y ser aprobada por la Junta Directiva.
- **Metodologías diferenciadas**: el Modelo debe establecer métodos específicos
  para **frutas** y para **hortalizas** por separado, identificar el **origen
  del recaudo por región y línea productiva**, y mantener **actualización
  constante** de la información. Se priorizan proyectos de fomento,
  infraestructura, comercialización y fortalecimiento de cadenas productivas
  presentados por organizaciones, pequeños y medianos productores.

---

## Solución (estado actual)

Un pipeline de datos en 6 tareas (T1–T6) que combina una **cascada de
distribución** con los modelos ML **como definidores del reparto del PNFH**:

1. **T1 — Dataset de share con manejo de outliers**
   (`preparar_dataset_share.py`): construye el target de participación
   `target_share = share histórico PNFH 2017-2026` (promedio de la
   participación departamental en la inversión PNFH de los últimos 10 años,
   desde `Histórico_Inversión_Departamental_PNFH_2017_2026.xlsx`), detecta
   outliers (IQR + z robusto MAD) y los trata con `log1p`/winsorización
   conservando las variables originales.
2. **T2 — Ridge LOOCV sobre log-share** (`modelo_ridge_share.py`): modelo
   lineal regularizado que predice el *share* de cada departamento con
   **leave-one-out cross-validation manual** (27 folds) y entrega coeficientes
   estandarizados como evidencia de qué variables guían la asignación.
3. **T3 — Random Forest LOOCV** (`modelo_rf_share.py`): segundo criterio
   independiente sobre el mismo target, con importancia por permutación y
   tablas de consistencia Ridge ↔ RF.
4. **T4 — Contraste modelo vs índice legacy** (`contraste_share_vs_indice.py`):
   responde formalmente si los modelos **replican o corrigen** el índice
   heredado (`Target_Inversion`) y cuánto pesa ese índice dentro de las
   predicciones. Su salida `share_promedio_modelos` es el **índice de equidad**
   que reparte el remanente PNFH en la cascada.
5. **T5 — Cascada de distribución 2027** (`aplicar_restricciones.py`):
   distribuye **BOLSA_2027 = $45.235.957.632** en cuatro etapas: fito fijo →
    proyectos fijos → PNFH (piso legal 50% del recaudo 2027 **corregido GS**,
    contando todo lo recibido + remanente por índice de equidad, sin objetivos
    de fomento activos) →
   otros/alianzas en $0 (deprecada: la hoja Alianzas_2026 fue eliminada y sus recursos se administran bajo Proyectos_2027). El **piso legal es inviolable**; el
   CAP anti-explosión fue **eliminado** (decisión 2026-09-19). Parámetros
   oficiales desde `data/Data_Parametros_2027.xlsx` vía `src/parametros_2027.py`
   (validación de totales ±$1 por hoja).
6. **T6 — Entregable final** (`generar_entregable_final.py`): genera
   `05_asignacion_final.xlsx` (2 hojas: `Produccion_SIPSA` y `Asignacion_2027`)
   y `07_validacion_modelo.xlsx` con **valores reales por modelo**
   (Ridge ≠ RF ≠ Promedio), desagregación PNFH/Fitosanitario/Proyectos/Otros,
   split Frutas/Hortalizas, regiones y tabla antes-vs-después.

**Resultado clave (corrida final 2026-10-14, escenario C7 con el recaudo base
del piso y el lado ML corregidos GS — variante C —, todos los asserts en
verde)**: 27/27 departamentos cumplen el piso legal; la suma de lo asignado
cuadra exactamente con BOLSA_2027 (residuo < $1). En el contraste contra la
inversión real 2026, el share del RF correlaciona **r = 0,8636** (MAE 0,89 pp)
y el `Monto_Final` **r = 0,7998** — el modelo **sigue el patrón real** del
Fondo. Chocó queda en 0,56% contra su real 0,38% (ver
[T5 — Cascada de distribución 2027](#t5--cascada-de-distribución-2027)).

### ¿Por qué esta arquitectura?

1. **El pipeline anterior no aportaba información**: en el entregable viejo las
   columnas `Asignacion_Final_Stacking/RF/Ridge` eran **idénticas entre sí** e
   iguales a `Target_Inversion` en los 27 departamentos. Tres modelos que
   repiten el índice no aportan nada — la evidencia está en
   `data/results/evidencia/t6_antes_vs_despues.csv` y en el diagnóstico T4.
2. **Predecir *share* (no monto) elimina la heterocedasticidad por tamaño**:
   modelar la participación departamental en vez del monto COP evita que los
   departamentos grandes dominen el error.
3. **El target histórico (2017-2026) es más estable que un solo año**: el
   promedio de 10 años de participación PNFH suaviza el ruido de cualquier
   ejercicio atípico. Con LOOCV, el target propio de un departamento **nunca
   entra en su predicción**.
4. **La cascada separa compromisos ya definidos de la bolsa flexible**:
   fitosanitario, proyectos y alianzas son compromisos existentes con valores
   por departamento; el PNFH es la única bolsa que el modelo reparte, con el
   piso legal como restricción dura (ver
   [T5 — Cascada de distribución 2027](#t5--cascada-de-distribución-2027)).

---

## Historia: qué había antes y por qué se cambió

### El pipeline anterior (legacy) — “índice = juez, modelo = auditor”

Hasta agosto de 2026 el repositorio funcionaba con un pipeline monolítico
(módulos de modelos/evaluación/equidad bajo `src/` + scripts standalone
legacy) con la siguiente filosofía:

- **La asignación era mecánica**: la regla era *piso 50% + Índice de Equidad
  Territorial (Escenario S1: 40% producción, 30% SIPSA, 30% fomento) +
  corrección post-hoc contra la inversión real 2026*. El reparto salía del
  **índice**, no de los modelos.
- **El ML actuaba solo como auditor**: Stacking, Random Forest y Ridge se
  entrenaban contra la inversión real 2026 (`Inv_Real_2026`) para *evidenciar*
  que los factores del índice explican la inversión pasada. La sección de
  modelos del README anterior decía explícitamente “El Machine Learning no
  decide la asignación”.

### Los problemas detectados

1. **Las asignaciones de los modelos eran columnas fantasma**: en
   `05_asignacion_final` las columnas `Asignacion_Final_Stacking`, `RF` y
   `Ridge` eran **idénticas entre sí e idénticas a `Target_Inversion`** en los
   27 departamentos. Los “suavizados” también repetían el índice. Tres modelos
   que no aportan información propia no justifican un entregable.
2. **Target circular / R² falso**: el esquema auditor que entrenaba contra el
   índice llegó a presentar R²≈1.0 en el test fold — un ajuste “perfecto” que
   era un artefacto de validar el índice contra sí mismo, no evidencia real.
3. **Chocó explotaba**: con el esquema anterior, Chocó recibía **$1.945M
   (2,96% de la bolsa) vs su inversión real 2026 de $157M (0,38%)** →
   **12,4×** su práctica real. La causa: el componente de fomento (`sF`)
   pesaba 78,7% en el índice de Chocó y el piso era $0 (sin recaudo
   domiciliado), por lo que la corrección post-hoc no lo contenía.
4. **Heterocedasticidad por tamaño**: modelar montos COP hacía que el error se
   concentrara en los departamentos grandes.

### Las decisiones

- **Agosto 2026 — replanteo “modelo define la asignación”**: tareas pequeñas
  con evidencia (T1→T6), target de share, manejo de outliers explícito y
  restricciones legales aplicadas después del modelo.
- **Septiembre 2026 — cascada 2027**: la bolsa de referencia pasó de la bolsa
   legacy (~$65,7 mil millones derivada de `Target_Inversion`) a la **bolsa neta
   oficial BOLSA_2027** desde `Data_Parametros_2027.xlsx` (entonces
   $44.084.297.010; actualizada a **$45.235.957.632** el 2026-10-19 por ajuste
   en Superávit y Otros Ingresos), con
   rubros fijos (fito, proyectos, alianzas) y PNFH como única bolsa flexible.
    El CAP anti-explosión fue **eliminado** (2026-09-19: el piso legal es
   inviolable y prima sobre cualquier tope). La regla especial de Chocó fue
   **eliminada** (2026-09-21): se asigna por piso legal + equidad como
   cualquier departamento. El objetivo de fomento de Sucre fue **eliminado**
   (2026-09-21): hoy ningún departamento tiene fomento activo (la maquinaria
   de top-up de T5 se conserva dormida). El escenario de producción pasó de
   C4 a **C7** (2026-09-21): empate estadístico entre ambos, decisión por
   coherencia de diseño (índice con 55% producción+abastecimiento).
- **30 de septiembre de 2026 — corrección GS del recaudo base del piso legal**:
  la base del piso (Art. 8 Ley 118/1994) pasó del recaudo **domiciliado**
  (hoja `Proyeccion_Recaudo`) al recaudo **corregido GS hacia origen**
  (variante B, hoja nueva `Proyeccion_Recaudo_GS_B`; constante
  `RECAUDO_2027_SHEET` de `src/config.py`), por mandato de la minuta del
  contrato: el piso opera sobre la "región de origen" del recaudo y el modelo
  debe "identificar el origen del recaudo por región y línea productiva". La
  corrección es **cero-suma** (el total del recaudo, Σ piso, bolsa PNFH y
  Σ Total_Recibido no cambian); la hoja oficial queda intacta como rollback.
  Esto **supera** la práctica del 2026-08-11 (piso sobre domicilio puro,
  distorsión atacada solo vía sF dentro del índice; ver
  [Índice de Equidad Territorial](#índice-de-equidad-territorial)).
- **14 de octubre de 2026 — variante C de la corrección GS (piso + lado ML)**:
  el slice Bogotá-origen del recaudo GS 2027 ($2.836,1 millones —
  intermediación de bodegas/corabastos reportada como origen Bogotá) que la
  variante B había dejado plegado dentro de Cundinamarca se redistribuye a
  los departamentos de origen real según el abastecimiento SIPSA del mercado
  de Bogotá (ventana 2024-2025, 4 fuentes). El piso pasó a la hoja
  `Proyeccion_Recaudo_GS_C` y el lado ML (archivo domicilio que alimenta las
  features) a `Proyeccion_recaudo_domicilio_GS_C_2027.xlsx` — misma corrección
  en ambos lados, sin doble corrección GS. Cero-suma; hojas B y oficial
  intactas como rollback. La brecha Cundinamarca−Antioquia en
  `Total_Recibido` quedó en ~$47,9 millones (decisión de la usuaria: aceptar,
  Cundinamarca es el abastecedor dominante real de las hortalizas de Bogotá).
- **Limpieza (septiembre 2026)**: el pipeline legacy fue **eliminado del
  repositorio** (los módulos de stacking/RF/alocación, evaluación y análisis
  de equidad de `src/`, los scripts standalone del esquema anterior y sus
  reportes de experimentos). Ya no es referencia: `run_pipeline.py` orquesta
  el camino oficial T1→T6 y `src/` conserva solo los módulos compartidos
  (`config.py`, `data_loader.py`, `wrangling.py`, `parametros_2027.py`).

---

## Arquitectura

### Estructura del repositorio

```
Inversion_Model/
├── data/                         # Datos fuente (excluidos de git)
│   ├── processed/                # Datos procesados (dataset_share*.csv, ml_dataset_features*.csv)
│   └── results/
│       ├── evidencia/            # Evidencia T1..T6 (t1_*.csv .. t6_*.csv, *_C4, *_C7, comparativos *_v4)
│       ├── analisis_gs/          # Evidencia corrección GS 2027 (corrección, impacto, series, mapeo, segmentación)
│       ├── 05_asignacion_final.xlsx   # Entregable: 2 hojas (Produccion_SIPSA + Asignacion_2027)
│       ├── 07_validacion_modelo.xlsx  # Validación vs inversión real 2026
│       └── 07_contraste_2026.csv      # Contraste contra inversión real 2026
├── results/                      # Entregables publicados (packs de evidencia, comparativo 2027 vs 2026,
│   └── proyeccion_origen_2027/   #   desgloses, trazabilidad GS) + proyección recaudo origen (input intermedio)
├── src/                          # Módulos compartidos del pipeline
│   ├── config.py                 # Constantes (BOLSA_2027, pesos del índice, modalidad única completos)
│   ├── data_loader.py            # Carga de datos fuente
│   ├── wrangling.py              # Feature engineering + índice de equidad + consolidaciones
│   ├── parametros_2027.py        # Parámetros oficiales 2027 (Data_Parametros_2027.xlsx, ±$1)
│   └── io_utils.py               # Escritura segura de Excel (temporal + reemplazo atómico + reintentos)
├── scripts/                      # Entry points ejecutables
│   ├── regenerate_ml_dataset.py        # Regenera ml_dataset_features.csv desde las fuentes
│   ├── generar_datasets_escenarios.py  # Datasets S1 / C4 / C7 (IPM + institucional)
│   ├── run_pipeline.py                 # Orquestador T1→T6 (--escenario C4|C7, default S1)
│   ├── run_pipeline_C7_proyectos_completos.py  # Wrapper oficial (escenario C7, proyectos completos)
│   ├── preparar_dataset_share.py       # T1 — dataset de share + outliers
│   ├── modelo_ridge_share.py           # T2 — Ridge LOOCV sobre log-share
│   ├── modelo_rf_share.py              # T3 — RF LOOCV sobre log-share
│   ├── contraste_share_vs_indice.py    # T4 — contraste modelos vs índice legacy
│   ├── aplicar_restricciones.py        # T5 — cascada de distribución 2027
│   ├── generar_entregable_final.py     # T6 — entregable final 05/07 (autoritativo)
│   ├── analisis_gs_2027.py             # Fase 1a — corrección GS domicilio→origen (variantes A/B)
│   ├── segmentacion_gs_2027.py         # Segmentación GS origen por región y línea productiva
│   ├── aplicar_correccion_gs.py        # Fase 2a — hoja 'Proyeccion_Recaudo_GS_B' (+ backup)
│   ├── aplicar_correccion_gs_ml.py     # Fase 2b — archivo ML '...GS_B_2027.xlsx'
│   ├── analisis_gs_sipsa_2027.py       # Fase 3a — variante C: Bogotá-origen por shares SIPSA
│   ├── aplicar_correccion_gs_c.py      # Fase 3b — hoja 'Proyeccion_Recaudo_GS_C' (+ backup)
│   ├── aplicar_correccion_gs_ml_c.py   # Fase 3c — archivo ML '...GS_C_2027.xlsx'
│   ├── corregir_trazabilidad_gs_detallada.py  # Corrección in-place de la trazabilidad GS detallada
│   ├── generar_comparativo_2027_vs_2026.py    # Comparativo 2027 vs 2026 (results/)
│   ├── generar_desglose_indice_equidad.py     # Desglose del índice de equidad C7 por depto
│   ├── generar_desglose_asignacion.py         # Desglose de la asignación final (results/)
│   ├── generar_comparativo_asignacion.py      # Comparativo asignación 2027 vs 2026 (data/results/)
│   ├── generar_evidencia_organizada.py        # Packs de evidencia (núcleo + soporte, fail-closed)
│   ├── generar_recaudo_gs_antes_despues.py    # Recaudo GS antes/después de la corrección
│   ├── proyectar_origen_2027.py        # Proyección recaudo origen 2027 (OLS frutas/hortalizas)
│   ├── contraste_2026.py               # Contraste contra inversión real 2026 (QA)
│   ├── verify_results.py               # Verificación de archivos y sumas (QA)
│   ├── evaluar_podar_rf.py              # Evaluación de la poda del RF (QA)
│   ├── graficar_correlaciones_t4.py     # Correlaciones T4 (QA)
│   ├── update_fitosanitario.py          # Mantenimiento de la hoja Fitosanitario_2027
│   └── run_tests.py                     # Ejecutor de la suite de pruebas
├── tests/                        # Suite de pruebas (17: invariantes legales y de datos, integridad, io_utils)
├── docs/                         # Documentación (guía de instalación/ejecución, proceso, entregable,
│   ├── scripts/                  #   fichas de metodología por línea de trabajo,
│   └── historicos/               #   y documentos de esquemas anteriores archivados)
├── pyproject.toml                # Configuración del proyecto (Python >=3.10,<3.14, pytest)
├── requirements.txt              # Dependencias de producción (con límites superiores)
└── requirements-dev.txt          # Dependencias de desarrollo (+ pytest, pytest-cov)
```

### Flujo del pipeline actual (T1–T6, escenario C7 = producción)

1. **Pre-pasos GS** (ya aplicados; ver [Pre-pasos GS](#pre-pasos-gs)) — corrigen el recaudo base del piso y el lado ML.
2. **Dataset**: `regenerate_ml_dataset.py` → `generar_datasets_escenarios.py` (produce `ml_dataset_features_C7.csv`, el de producción).
3. **Pipeline**: `run_pipeline.py --escenario C7` ejecuta en orden estricto:

| Tarea | Script | Salida principal |
|---|---|---|
| T1 | `preparar_dataset_share.py` | `dataset_share.csv` + `evidencia/t1_*.csv` |
| T2 | `modelo_ridge_share.py` | `evidencia/t2_*.csv` (LOOCV, métricas, coeficientes) |
| T3 | `modelo_rf_share.py` | `evidencia/t3_*.csv` (LOOCV, métricas, importancia, consistencia) |
| T4 | `contraste_share_vs_indice.py` | `evidencia/t4_*.csv` |
| T5 | `aplicar_restricciones.py` | `evidencia/t5_*.csv` (cascada 2027) |
| T6 | `generar_entregable_final.py` | `05_asignacion_final.csv/.xlsx` + `07_validacion_modelo.csv/.xlsx` + `t6_antes_vs_despues.csv` |

Con `--escenario`, los entregables y la evidencia se copian además con sufijo
(`_C4`, `_C7`); los archivos sin sufijo quedan con la última corrida.

---

## Pipeline oficial (detalle)

### T1 — Dataset de share con manejo de outliers

`scripts/preparar_dataset_share.py` construye el dataset con target de
**participación histórica** (no monto, no mezcla 70/30):

```
Share_Historico_Prom_d = promedio_2017_2026(Inversion_PNFH_d / Inversion_PNFH_total_año)
target_share           = Share_Historico_Prom   (renormalizado a Σ=1)
```

- Fuente del target: `data/Histórico_Inversión_Departamental_PNFH_2017_2026.xlsx`
  (hoja `Historico_Inversion_PNFH`).
- `share_real` (participación de `Inv_Real_2026`) y `share_productores` se
  conservan como columnas de referencia/feature; **ya no forman el target**.
- Los ajustes de política (fomento especial) viven en la cascada (T5), no en el
  target: el `target_share` es puramente histórico.
- Detección de outliers (ver [Manejo de outliers](#manejo-de-outliers)).
- Tratamiento: `log1p` en 16 variables, clip por percentiles 5–95 para
  `Indice_Equidad`, clip por IQR para `Fuga_Neta` y `Productores_Tendencia`,
  winsorización de `target_share` solo si hay ceros exactos.
- Salidas: `data/processed/dataset_share.csv`,
  `data/results/evidencia/t1_outliers_por_depto.csv`,
  `t1_distribucion_antes_despues.csv`.

### T2 — Ridge LOOCV sobre log-share

`scripts/modelo_ridge_share.py` — modelo lineal regularizado (L2):

- `y = log(target_share)`; la predicción vuelve con `np.exp` y se reescala
  proporcionalmente a Σ=1.
- **LOOCV manual de 27 pliegues** (26 train / 1 test por departamento);
  `StandardScaler` ajustado **solo sobre el train** de cada pliegue (sin fuga
  de información).
- `ALPHA_RIDGE = 1.0`, `SEMILLA = 42`, `FEATURES` = 19 (16 `log_*` + 3
  `winsor_*`).
- Métricas de la corrida C7: MAE 0,0087 · RMSE 0,0118 · R² 0,817 ·
  Spearman 0,921 (`t2_metricas_ridge_C7.csv`).
- Chequeo `ratio_pred_real`: OK si `0.5 ≤ ratio ≤ 2.0`, ALARMA si `> 5×`
  (nadie debe quedar absurdo).
- Salidas: `t2_loocv_ridge_por_depto.csv`, `t2_metricas_ridge.csv`,
  `t2_coeficientes_ridge.csv` (evidencia de qué variables guían la asignación),
  `t2_evidencia_choco.csv`.

### T3 — Random Forest LOOCV

`scripts/modelo_rf_share.py` — segundo criterio independiente:

- Mismo target `log(target_share)` → `exp` → reescalado proporcional.
- `N_ESTIMADORES = 500`, `MIN_SAMPLES_LEAF = 2`, `MAX_DEPTH = None`,
  `SEMILLA = 42`.
- **Importancia por permutación** (`n_repeats = 10`, scoring R²).
- **Consistencia Ridge ↔ RF** (corrida C7): Pearson 0,903 y Spearman 0,927
  entre los *shares* predichos (`t3_correlaciones_C7.csv`).
- Métricas de la corrida C7: MAE 0,0077 · RMSE 0,0121 · R² 0,806 ·
  Spearman 0,925 (`t3_metricas_rf_C7.csv`).
- Salidas: `t3_loocv_rf_por_depto.csv`, `t3_metricas_rf.csv`,
  `t3_importancia_permutacion.csv`, `t3_consistencia_ridge_rf.csv`,
  `t3_correlaciones.csv`, `t3_evidencia_choco.csv`.

### T4 — Contraste modelo vs índice legacy

`scripts/contraste_share_vs_indice.py` — ¿los modelos **replican o corrigen**
el índice heredado `Target_Inversion`?

- `share_indice = Target_Inversion / Σ(Target_Inversion)`;
  `share_promedio_modelos = (share_ridge + share_rf) / 2`. Este promedio es el
  **índice de equidad** que reparte el remanente PNFH en T5.
- Bandera por departamento (`UMBRAL_BANDERA = 0.005`, 0,5 pp): `sobreasigna`,
  `subasigna` o `adecuado`.
- **Peso del índice dentro del modelo** (corrida C7): el índice legacy solo
  explica R² = 0,606 de las predicciones del promedio; en la regresión
  múltiple el beta estandarizado del índice es 0,232 frente a 0,837 de
  productores. El modelo usa el índice como una variable más, no como amo.
- Corrida C7: Pearson modelo vs real 0,896 (índice: 0,818); MAE modelo 0,0093
  vs índice 0,0162 (`t4_metricas_contraste_C7.csv`).
- Salidas: `t4_comparacion_por_depto.csv`, `t4_metricas_contraste.csv`,
  `t4_peso_indice.csv`, `t4_casos_bandera.csv`.

### T5 — Cascada de distribución 2027

`scripts/aplicar_restricciones.py` — el motor de la distribución. Trabaja
directamente a escala **BOLSA_2027 = $45.235.957.632 COP** (valor neto total
2027 de `Data_Parametros_2027.xlsx`), sin re-escalados entre bolsas:

```
BOLSA_2027 (bolsa neta)   = $45.235.957.632

Etapa 1  Fitosanitario    = $ 8.188.388.813   (fijo, hoja Fitosanitario_2027)
Etapa 2  Proyectos        = $ 3.303.135.666   (fijo, hoja Proyectos_2027 — cartera
                                               completa, única modalidad)
Etapa 3  PNFH             = $33.744.433.153   (única bolsa flexible)
   3a  Piso legal duro: cada departamento debe recibir ≥ 50% de su recaudo
       2027 CORREGIDO GS (región de origen; hoja 'Proyeccion_Recaudo_GS_C')
       contando TODO lo recibido (fito + proyectos + PNFH + otros).
       Los faltantes se cubren PRIMERO desde la bolsa PNFH.
       (Ley 118/1994, Art. 8 — inviolable). Corrida 2027: 16 de 27 departamentos requirieron cobertura de piso ($12.819.430.393)
     3b  Remanente ($20.925.002.760): se reparte íntegramente por el share
        del índice de equidad (share_promedio_modelos de T4). Fomento
        especial: sin objetivos activos — la maquinaria de top-up suave se
        conserva intacta y dormida en el script (OBJETIVOS_FOMENTO = {};
        una entrada la reactiva).
Etapa 4  Otros/alianzas   = $           0   (DEPRECADA: la hoja Alianzas_2026 fue
                                               eliminada; sus recursos se administran
                                               bajo Proyectos_2027)
```

- **El CAP anti-explosión fue eliminado** (decisión 2026-09-19: el piso legal
  es inviolable). `CAP_FRACCION = None` en `src/config.py` queda reservado para
  una eventual reactivación; la columna `Toca_CAP` se conserva siempre `False`
  (deprecada).
- **Base del piso legal — recaudo corregido GS (desde 2026-10-14, variante C)**:
  el piso se calcula sobre el recaudo 2027 **corregido GS hacia origen
  (variante C)**, hoja `Proyeccion_Recaudo_GS_C` leída por
  `src/parametros_2027.py::cargar_recaudo_2027()` (constante
  `RECAUDO_2027_SHEET` de `src/config.py`), por mandato de la minuta del
  contrato (el Art. 8 de la Ley 118/1994 opera sobre la "región de origen";
  "identificar el origen del recaudo por región y línea productiva"). Solo se
  mueve el origen GS atribuido ($6.472,5M de $9.365,9M GS domicilio 2027; el
  gap no atribuido, $2.893,5M, queda en las sedes); dentro de ese origen
  atribuido, el slice Bogotá-origen ($2.836,1M: intermediación de
  bodegas/corabastos) se redistribuye a los departamentos de origen real
  según el abastecimiento SIPSA del mercado de Bogotá (ventana 2024-2025, 4
  fuentes) en vez de quedar plegado en Cundinamarca. La corrección es
  **cero-suma** y las hojas `Proyeccion_Recaudo` (oficial, domicilio) y
  `Proyeccion_Recaudo_GS_B` (variante B) se conservan intactas como base de
  auditoría y rollback. Fases, backup y
  evidencia: [`docs/proceso_completo_pipeline.md`](docs/proceso_completo_pipeline.md).
- La bolsa PNFH es el **único rubro no fijo** y **absorbe el excedente**
   ($580.904.962 sobre la referencia PNFH 2026 de $32.500M, +1,8%).
- **Guaviare y Chocó** no tienen recaudo 2027 en la hoja oficial; con la
  corrección GS (variante C: ambos reciben share SIPSA del Bogotá-origen)
  pasan a tener recaudo 2027 y piso ($8.709.518 → piso $4.354.759 y
  $446.514 → piso $223.257), **auto-cubierto** por sus rubros fijos
  (PNFH_Piso $0 en ambos): su PNFH sale del reparto por equidad. **Chocó no
  tiene regla especial** (eliminada 2026-09-21).
- Parámetros oficiales desde `data/Data_Parametros_2027.xlsx` vía
  `src/parametros_2027.py`, con validación de totales **±$1 por hoja**
  (recaudo 2027, fito, proyectos, alianzas). Bogotá D.C. se consolida en
  Cundinamarca y Urabá en Antioquia antes de calcular el piso.
- Verificaciones duras en el script: 27/27 cumplen piso, suma
  `Total_Recibido` = BOLSA_2027 (±$1), sin montos negativos.
- Salidas: `t5_asignacion_final_modelo.csv` (trazabilidad completa por etapa),
  `t5_metricas_restricciones.csv`, `t5_casos_clave.csv`.

### T6 — Entregable final

`scripts/generar_entregable_final.py` — el script **autoritativo** de salida:

- **`data/results/05_asignacion_final.csv`** (27 × 36 columnas): tabla plana
  completa con producción, recaudos, shares, asignaciones por modelo
  (`Asignacion_Ridge ≠ Asignacion_RF ≠ Asignacion_Modelo_Promedio`),
  `Monto_Final` (fito + proyectos + PNFH), `Total_Recibido` (+ otros), y la
  trazabilidad de la cascada (`Fito_Asignado`, `Proyectos_Asignado`,
  `PNFH_Piso`, `PNFH_Equidad`, `PNFH_Fomento`, `PNFH_Total`,
  `Otros_Alianzas`). `Target_Inversion` se reporta reescalado a BOLSA_2027.
- **`data/results/05_asignacion_final.xlsx`** — entregable humano en **2
  hojas**: `Produccion_SIPSA` (producción EVAS y volúmenes SIPSA por depto,
  con pesos frutas/hortalizas) y `Asignacion_2027` (recaudos, shares,
  asignaciones por modelo y desagregación PNFH/Fitosanitario/Proyectos/Otros).
- **`data/results/07_validacion_modelo.xlsx`** (hojas `Por Departamento` y `Por
  Region`) y `.csv`: `Inv_Real_2026` cruda, `Inv_Real_2026_Escalado` =
  `share_real × BOLSA_2027`, errores del modelo y final, más la desagregación
  PNFH/Fitosanitario/Proyectos/Otros.
- **`data/results/evidencia/t6_antes_vs_despues.csv`**: compara el valor de
  referencia del esquema anterior (`Asignacion_Final_Stacking` del 05 viejo si
  existe; si no, `Target_Inversion`) contra el nuevo `Monto_Final`.
- Split Frutas/Hortalizas: `Peso_Frutas_Origen = Recaudo_Origen_Frutas /
  Σ(Recaudo_Origen)` (0,5 si suma 0); `Monto_Final_Frutas = Monto_Final ·
  Peso_Frutas_Origen`. Distribución nacional resultante (C7): 77,4% frutas /
  22,6% hortalizas.

---

## Manejo de outliers

`preparar_dataset_share.py` aplica **detección y tratamiento** de outliers
antes de entrenar, para que ningún departamento dispare la asignación:

**Detección** (un valor es outlier si cumple *cualquiera*):

- **IQR clásico**: fuera de `[Q1 − 1.5·IQR, Q3 + 1.5·IQR]`.
- **z robusto MAD**: `|z| > 3.0` con `z = 0.6745 · (x − mediana) / MAD`.
- **Estructural**: departamentos con recaudo domiciliado = 0 (sin piso legal).

**Tratamiento** (conserva las variables originales, crea versiones tratadas):

- `log1p` en 16 variables (`log_*`) para comprimir colas largas.
- Clip por percentiles 5–95 para `Indice_Equidad`.
- Clip por IQR para `Fuga_Neta` y `Productores_Tendencia`.
- Winsorización del `target_share` (clip 0.001–0.999) solo si hay ceros
  exactos, renormalizado a Σ=1.

**Variables graves** monitoreadas: `Recaudo_Domicilio`, `Fuga_Neta`,
`Target_Inversion`, `Produccion_EVAS`.

**Por qué es necesario**: sin este tratamiento, el esquema anterior llevó a
Chocó a 12,4× su inversión real 2026 (el share suavizado legacy explotaba el
componente de fomento). Con el target histórico, el manejo de outliers y la
estructura LOOCV, la predicción de Chocó queda en rango razonable (RF 1,95×,
Ridge 3,62× en LOOCV, `t3_evidencia_choco_C7.csv`) y su asignación final en
0,56% contra su real de 0,38%.

---

## Modelos (rol: definen el reparto del PNFH)

Ambos modelos predicen `log(target_share)` con LOOCV manual de 27 pliegues,
reescalan proporcionalmente a Σ=1 y usan las mismas 19 features. Sus *shares*
se promedian (T4) y ese promedio reparte el remanente PNFH de la cascada (T5).

### Ridge (L2)
- `alpha = 1.0`, `StandardScaler` por pliegue (solo train).
- Máxima transparencia: coeficientes estandarizados en
  `t2_coeficientes_ridge.csv`.

### Random Forest
- 500 estimadores, `min_samples_leaf = 2`, `max_depth = None`, `seed = 42`.
- Importancia por permutación (`n_repeats = 10`).

### Consistencia entre modelos (corrida C7)
- Pearson 0,903 y Spearman 0,927 entre `share_predicha_ridge` y
  `share_predicha_rf` (`t3_correlaciones_C7.csv`).
- Si los dos modelos independientes coinciden en la dirección, la asignación
  es robusta; las diferencias se documentan por departamento en
  `t4_comparacion_por_depto.csv`.

### Qué pesa más (corrida C7)

| Feature | Coef. Ridge | Importancia RF | Lectura |
|---|---|---|---|
| `log_Productores_2026` | **0,520** | 0,303 | Señal dominante |
| `log_Productores_Prom` | 0,417 | **0,316** | Señal dominante |
| `log_SIPSA_Hortalizas` | 0,428 | 0,002 | Pesa en Ridge, no en RF |
| `log_Target_Inversion` (índice legacy) | 0,120 | 0,0013 (posición 11/19) | Presente, no dominante |
| `winsor_Indice_Equidad` | −0,042 | 0,0004 | Marginal en el modelo |

**Hallazgo central**: la señal dominante de la asignación es la **capacidad
productiva medida por productores** — no el índice heredado ni el índice de
equidad. El modelo encontró señal propia que el esquema viejo ocultaba.

---

## Índice de Equidad Territorial

El índice **ya no es el mecanismo de asignación directa**: su share
(`share_promedio_modelos` de T4) reparte el remanente PNFH de la cascada, y
sus componentes son features del modelo.

**Escenario C7 (producción)**: incorpora pobreza (IPM) y desempeño
institucional, además de los 3 componentes originales, con
producción+abastecimiento al 55% del índice:

```
Indice_Equidad_C7 = 0.30 · sP + 0.25 · sS + 0.15 · sF + 0.15 · sIPM + 0.15 · sInst

sP    = Produccion_EVAS / Σ(Produccion_EVAS)          — share productivo
sS    = Volumen_SIPSA_Total / Σ(SIPSA_Total)          — share comercial
sF    = max(0, Recaudo_Origen − Recaudo_Domicilio) / Σ — share de fomento (fuga neta)
sIPM  = IPM_2025 / Σ(IPM_2025)                        — pobreza multidimensional (DANE)
sInst = Indice_Institucional / Σ(Indice_Institucional) — desempeño institucional (DNP)
```

- **Política del piso vs sF (actualizada 2026-10-14)**: el piso legal ya no se
  calcula sobre el recaudo domiciliado sino sobre el **recaudo corregido GS
  (variante C)** por mandato de la minuta — la porción GS de la distorsión de
  sede fiscal se corrige **en la base del piso**, no solo dentro del índice.
  El componente **sF sigue vigente** para la distorsión residual **NO-GS**
  (recaudo sin atribución de origen por los recaudadores). Corregido
  (Fase 3c, 2026-10-14): el lado domicilio del dataset ML usa la misma
  variante C (`Proyeccion_recaudo_domicilio_GS_C_2027.xlsx`), de modo que sF
  opera sobre el domicilio corregido y se evita la doble corrección GS.
  Detalle:
  [`docs/historicos/escenarios_indice_equidad.md`](docs/historicos/escenarios_indice_equidad.md),
  sección 12.
- **C7 fue adoptado el 2026-09-21** por coherencia de diseño tras un empate
  estadístico con C4 (corridas completas de ambos sin fomento: invariantes
  idénticos, métricas de modelo casi idénticas y ningún departamento moviéndose
  más de $20M): el índice pondera producción+abastecimiento en 55% (C4: 50%) y
  reduce el peso fiscal de la fuga, en línea con la política de beneficiar a
  los departamentos por abastecimiento y producción. C4 queda como alternativa
  (`--escenario C4`).
- El **Escenario S1** (Prod 40% + SIPSA 30% + Fomento 30%) queda como
  escenario legacy/default del orquestador (`run_pipeline.py` sin `--escenario`).
- La bolsa total **ya no la define `Target_Inversion`**: la define
  `Data_Parametros_2027.xlsx` (BOLSA_2027 = $45.235.957.632). El
  `Target_Inversion` (reescalado a BOLSA_2027) se conserva como referencia y
  feature del modelo.
- Justificación estadística y comparativa de escenarios:
  [`docs/historicos/escenarios_indice_equidad.md`](docs/historicos/escenarios_indice_equidad.md)
  y los comparativos vigentes
  `data/results/evidencia/comparativo_escenarios_indice_v4.csv` /
  `escenarios_indice_por_departamento_v4.csv`.

---

## Datos de entrada (activos)

| Archivo (`data/`) | Contenido |
|---|---|
| `Toneladas abastecidas por departamento de origen (2018–2026).csv` | SIPSA: toneladas abastecidas por depto de origen |
| `RECAUDO_DOMICILIO_2021_2026.xlsx` | Recaudo por sede fiscal 2021-2026 |
| `RECAUDO_ORIGEN_2021_2026.xlsx` | Recaudo por origen real 2021-2026 |
| `Resumen_Inversion_2017_2026.xlsx` | Totales nacionales y productores por depto |
| `Area_Produccion_2019-2027.xlsx` | EVAS: producción y área 2019-2026 + proyección 2027 (Holt-Winters) |
| `Proyeccion_recaudo_domicilio_GS_C_2027.xlsx` | Base del lado ML: proyección domicilio 2027 corregida GS (variante C; el original `Proyeccion_recaudo_domicilio_2027.xlsx` y el `_GS_B_2027` quedan como rollback) |
| `Control_modelo_2026.xlsx` | Inversión real 2026 (validación) |
| `Histórico_Inversión_Departamental_PNFH_2017_2026.xlsx` | Target: share histórico PNFH por depto 2017-2026 |
| `Data_Parametros_2027.xlsx` | Parámetros oficiales cascada 2027: recaudo (hoja oficial `Proyeccion_Recaudo` + corregidas GS `Proyeccion_Recaudo_GS_B`/`Proyeccion_Recaudo_GS_C`, base del piso), fito, proyectos, alianzas, control |
| `Proyección CFH 2027.xlsx` | Fuente de la corrección GS (grandes superficies): proyección CFH por recaudador; la leen `analisis_gs_2027.py`, `segmentacion_gs_2027.py`, `analisis_gs_sipsa_2027.py` y los `aplicar_correccion_gs*.py` |
| `Costos por componente Fito 2027 NP2.xlsx` | Fuente de mantenimiento del fitosanitario: la lee `update_fitosanitario.py` para actualizar la hoja `Fitosanitario_2027` de `Data_Parametros_2027.xlsx` |
| `anex-PMultidimensional-Departamental-2025.xlsx` | IPM DANE 2025 (escenarios C4/C7) |
| `2026-06-22_Resultados_vig2025_territorio.xlsx` | Índice de Desempeño Institucional DNP (escenarios C4/C7) |

Input intermedio: `results/proyeccion_origen_2027/` (proyección de recaudo
origen 2027, generada por `scripts/proyectar_origen_2027.py` con OLS por
línea frutas/hortalizas).

### Evidencia histórica sin generador activo

Cuatro archivos de evidencia se conservan aunque su script generador ya no
está en el repositorio (fueron producidos durante el análisis de escenarios
y de la corrección GS, septiembre–octubre de 2026, con scripts exploratorios
retirados en limpiezas posteriores). Son **entradas fail-closed** de
`generar_evidencia_organizada.py` — el pack de evidencia exige que existan —
y evidencia verificada de esos análisis; no se regeneran en una corrida
normal del pipeline:

| Archivo (`data/results/`) | Origen |
|---|---|
| `evidencia/escenarios_indice_por_departamento_v4.csv` | Comparación de escenarios C1–C7 + S1 del índice por departamento (selección de escenario) |
| `evidencia/comparativo_escenarios_indice_v4.csv` | Tabla de 8 métricas comparando escenarios (base del análisis "C7 gana en 5 de 8 métricas") |
| `analisis_gs/gs_t5_contraste_B_vs_C.csv` | Contraste de la cascada T5 bajo recaudo GS variante B vs C |
| `analisis_gs/gs_t5_equidad_contraste_ML_B_vs_C.csv` | Contraste del lado ML (bolsa de equidad) bajo variante B vs C |

---

## Requisitos

- **Python >= 3.10, < 3.14** (ver `pyproject.toml`)
- Entorno conda `data_analysis` (u otro entorno virtual)

### Dependencias

```
numpy>=1.24.0,<2.2.0
scipy>=1.10.0,<1.15.0
pandas>=2.0.0,<2.3.0
scikit-learn>=1.3.0,<1.6.0
matplotlib>=3.7.0,<3.10.0
openpyxl>=3.1.0,<3.2.0
statsmodels>=0.14.0,<0.15.0
```

(producción: `requirements.txt`; desarrollo —incluye pytest y pytest-cov
para la suite de pruebas—: `requirements-dev.txt`. El pipeline oficial ya no
genera gráficos, pero matplotlib se conserva como dependencia.)

### Instalación

```bash
git clone <url del repositorio>
cd Inversion_Model
pip install -r requirements.txt
```

Colocar los archivos fuente de la tabla anterior en `data/` (están fuera de
git) y las proyecciones de origen en `results/proyeccion_origen_2027/`.

---

## Uso

### Camino oficial (ver [Quickstart](#quickstart))

```powershell
$env:PYTHONIOENCODING='utf-8'
python scripts/regenerate_ml_dataset.py        # dataset base desde fuentes
python scripts/generar_datasets_escenarios.py # S1 / C4 / C7
python scripts/run_pipeline.py --escenario C7 # T1→T6 (producción)
```

`run_pipeline.py` ejecuta las 6 tareas **en orden** con logging por tarea,
detención ante fallo y resumen de entregables. Sin `--escenario` corre S1;
los escenarios válidos son `C4` y `C7`. La modalidad de proyectos es
**única: completos** (todos los proyectos de la hoja `Proyectos_2027`); la
antigua modalidad `--proyectos seleccionados` fue eliminada el 03/11/2026
en la depuración del pipeline.

### Por tareas individuales

```powershell
python scripts/preparar_dataset_share.py        # T1
python scripts/modelo_ridge_share.py           # T2
python scripts/modelo_rf_share.py              # T3
python scripts/contraste_share_vs_indice.py    # T4
python scripts/aplicar_restricciones.py        # T5
python scripts/generar_entregable_final.py     # T6
```

> Los scripts son **independientes entre sí** (cada uno lee las salidas del
> anterior desde disco), así que pueden ejecutarse en orden o por partes.
> Salidas en `data/results/evidencia/` y `data/results/`.

### Scripts de apoyo

```powershell
# Evidencia y entregables derivados
python scripts/generar_comparativo_2027_vs_2026.py   # comparativo 2027 vs 2026 (results/)
python scripts/generar_desglose_indice_equidad.py    # desglose del índice C7 por depto
python scripts/generar_desglose_asignacion.py        # desglose de la asignación final
python scripts/generar_comparativo_asignacion.py     # comparativo de la asignación 2027 vs 2026
python scripts/generar_evidencia_organizada.py       # packs de evidencia (núcleo + soporte, fail-closed)
python scripts/generar_recaudo_gs_antes_despues.py   # recaudo GS antes/después de la corrección

# QA y mantenimiento
python scripts/proyectar_origen_2027.py   # proyección recaudo origen 2027 (OLS)
python scripts/contraste_2026.py          # contraste contra inversión real 2026 (QA)
python scripts/verify_results.py          # verificación de archivos y sumas (QA)
python scripts/update_fitosanitario.py    # mantenimiento de la hoja Fitosanitario_2027
```

### Pruebas

La suite (17 pruebas) valida las invariantes legales y de datos sobre los
resultados vigentes, la integridad del repositorio y la escritura segura de
Excel (`io_utils`). Es segura de correr en cualquier momento: solo lee CSVs
existentes y escribe en directorios temporales.

```powershell
python scripts/run_tests.py   # expectativa: "Ran 17 tests ... OK"
```

> Nota (Windows/PowerShell): si se redirige la salida con `2>&1`, el exit
> code puede reportarse como 1 aunque todas las pruebas pasen — unittest
> escribe el progreso a stderr. Ejecutar sin redirección o verificar
> `$LASTEXITCODE`.

### Pre-pasos GS (corrección del recaudo base del piso y del lado ML; ya aplicados 2026-10-14)

```powershell
python scripts/analisis_gs_2027.py           # Fase 1a: vector corregido (variantes A/B)
python scripts/segmentacion_gs_2027.py       # origen GS por región y línea productiva
python scripts/aplicar_correccion_gs.py      # Fase 2a: hoja 'Proyeccion_Recaudo_GS_B' (+ backup)
python scripts/aplicar_correccion_gs_ml.py   # Fase 2b: archivo ML '...GS_B_2027.xlsx'
python scripts/analisis_gs_sipsa_2027.py     # Fase 3a: variante C + shares SIPSA (54 checks)
python scripts/aplicar_correccion_gs_c.py    # Fase 3b: hoja 'Proyeccion_Recaudo_GS_C' (+ backup)
python scripts/aplicar_correccion_gs_ml_c.py # Fase 3c: archivo ML '...GS_C_2027.xlsx'
```

> Solo necesarios si se regenera la base del piso o del lado ML: `analisis_gs`
> calcula el vector corregido (variantes A/B), `segmentacion_gs` produce la
> evidencia de origen por región y línea productiva, `aplicar_correccion_gs`
> y `aplicar_correccion_gs_ml` aplican la variante B al workbook y al archivo
> ML, y `analisis_gs_sipsa` + `aplicar_correccion_gs_c` +
> `aplicar_correccion_gs_ml_c` construyen y aplican la variante C
> (Bogotá-origen redistribuido por abastecimiento SIPSA) sobre ambos lados
> (backup con estampa en `data/backups/`; hojas oficial y B intactas;
> rollback = apuntar `RECAUDO_2027_SHEET`/`PROYECCION_DOMICILIO_PATH` de
> vuelta a `'Proyeccion_Recaudo_GS_B'`/`'...GS_B_2027.xlsx'`).

---

## Reportes generados

### Camino oficial (T1–T6)

| Archivo | Contenido |
|---|---|
| `data/processed/dataset_share.csv` | Dataset de share con outliers tratados (T1) |
| `data/results/evidencia/t1_*.csv` | Outliers por depto y distribución antes/después |
| `data/results/evidencia/t2_*.csv` | Ridge LOOCV: predicciones, métricas, coeficientes, Chocó |
| `data/results/evidencia/t3_*.csv` | RF LOOCV: predicciones, métricas, importancia, consistencia |
| `data/results/evidencia/t4_*.csv` | Contraste modelos vs índice legacy, peso del índice, banderas |
| `data/results/evidencia/t5_*.csv` | Cascada 2027: asignación por etapa, métricas, casos clave |
| `data/results/evidencia/t6_antes_vs_despues.csv` | Esquema anterior vs nuevo por depto |
| `data/results/evidencia/comparativo_escenarios_indice_v4.csv` (+ `*_v4.png`) | Comparativo vigente de escenarios del índice |
| `data/results/analisis_gs/*.csv` + `gs_segmentacion_2027.xlsx` | Evidencia corrección GS 2027: corrección (variantes A/B y **C**: `gs_correccion_2027_GS_C.csv`, `gs_sipsa_bogota_shares.csv`, `gs_contraste_B_vs_C.csv`, `gs_t5_contraste_B_vs_C.csv`, `gs_t5_equidad_contraste_ML_B_vs_C.csv`), impacto, series anuales, mapeo de productos y segmentación del origen GS por región y línea productiva |
| `data/results/05_asignacion_final.csv/.xlsx` | **Entregable**: 2 hojas (Produccion_SIPSA + Asignacion_2027) |
| `data/results/07_validacion_modelo.xlsx/.csv` | **Validación**: error de modelo y final vs inversión real 2026 |
| `data/results/07_contraste_2026.csv` | Contraste 2026: correlaciones y divergencias por depto |

Con `--escenario C4|C7`, los entregables y evidencia se copian con sufijo
(`05_asignacion_final_C7.xlsx`, `t5_metricas_restricciones_C4.csv`, ...). Los
archivos sin sufijo reflejan la última corrida (producción: C7). La corrida
corregida GS (2026-09-30) dejó además copias de línea base `_PRE_GS`
(`05_asignacion_final_PRE_GS.*`, `07_validacion_modelo_PRE_GS.*` y
`t5_asignacion_final_modelo_PRE_GS.csv`, todas del 29/09): son el antes/después
oficial de la corrección GS. La corrida variante C (2026-10-14) dejó además
copias `_GS_C_ML_B` (`05_asignacion_final_GS_C_ML_B.*`,
`07_validacion_modelo_GS_C_ML_B.*`, `t4_comparacion_por_depto_GS_C_ML_B.csv`
y `t5_asignacion_final_GS_C_ML_B.csv`, del estado Fase 3b) y los contrastes
B→C en `data/results/analisis_gs/`.

---

## Documentación

| Documento | Descripción |
|---|---|
| [`docs/guia_instalacion_y_ejecucion.md`](docs/guia_instalacion_y_ejecucion.md) | Guía de instalación, entorno y ejecución del pipeline (Windows/Linux) |
| [`docs/proceso_completo_pipeline.md`](docs/proceso_completo_pipeline.md) | Documentación completa del pipeline T1–T6 y la cascada 2027 |
| [`docs/entregable_2027.md`](docs/entregable_2027.md) | Documento de presentación del modelo 2027 para la Junta Directiva |
| [`docs/documentacion_tecnica_modelo_reinversion.md`](docs/documentacion_tecnica_modelo_reinversion.md) | Especificación técnica del modelo |
| [`docs/scripts/`](docs/scripts/) | Fichas de metodología por línea de trabajo (índice de equidad, proyección origen, variantes GS) |
| [`docs/historicos/`](docs/historicos/) | Documentos de esquemas anteriores, archivados (contexto, fundamento matemático, wrangling, escenarios) |

---

## Stack Tecnológico

| Componente | Tecnología |
|---|---|
| Lenguaje | Python 3.10+ |
| ML / Stats | scikit-learn (Ridge, RandomForest, permutación), statsmodels (OLS proyección origen) |
| Datos | pandas, numpy |
| Excel I/O | openpyxl |
| Arquitectura | Scripts T1–T6 por tarea + módulos compartidos `src/` |

---

## Próximos pasos

1. **Fomento especial**: sin objetivos activos (el objetivo de Sucre fue
   eliminado el 2026-09-21, tras el de Chocó); el monto deseado para Sucre
   sigue en evaluación como posible objetivo futuro — la maquinaria de top-up
   de T5 lo activaría sin cambios de código.
2. **Tests unitarios** — pytest para `preparar_dataset_share.py` (outliers) y
   `aplicar_restricciones.py` (cascada/piso), las reglas más críticas.
3. **Pipeline con DAG** — Migrar a Prefect o Dagster para orquestación con
   reintentos, logging y monitoreo.
4. **Configuración por entorno** — separar rutas y parámetros en `config.yaml`.
5. **Validación de datos fuente** — schema validator (pandera o Great
   Expectations) para detectar cambios estructurales en los Excel.

---

## Licencia

MIT — ver [LICENSE](LICENSE).
