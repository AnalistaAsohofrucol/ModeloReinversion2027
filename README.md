# Modelo de Reinversión — Fondo Nacional de Fomento Hortifrutícola

[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue)](https://python.org)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow)](LICENSE)
[![Code style](https://img.shields.io/badge/code%20style-PEP8-black)](https://peps.python.org/pep-0008/)

Modelo de asignación territorial del valor neto de inversión 2027 del Fondo Nacional de Fomento
Hortifrutícola (FNFH), administrado por ASOHOFRUCOL.

**Estado vigente: Corrida 13 (11 de diciembre de 2026), base del informe oficial.**

| Concepto | Valor (COP) |
|---|---:|
| Meta de recaudo 2027 | 62.078.637.796 |
| Reserva del Fondo (no se reinvierte) | 1.000.000.000 |
| Valor neto disponible para inversión 2027 | 47.331.142.426 |
| Meta mínima de inversión (50 %, Ley 118 de 1994, art. 8) | 23.624.324.133 |
| Asignación adicional (Fomento) | 23.706.818.293 |
| Proyectos de inversión formulados 2027 | 45.260.446.603 |
| Valor disponible para invertir | 2.070.695.823 |

- Los 26 departamentos del alcance cumplen la meta mínima de inversión, y las 6 regiones la cumplen al 100 % con
  los proyectos formulados.
- Desde la Corrida 12 Guaviare sale del modelo: no tiene recaudo por domicilio ni inversión programada para 2027.
  Su recaudo atribuido por SIPSA ($8,7 M) se reparte entre los demás departamentos de origen (paso GV): equivale a
  calcular las participaciones SIPSA del recaudo con origen Bogotá sin Guaviare, por eso no aparece en las tablas.
- 11-dic-2026 (tarde): ajustes de redacción del informe (definición única de la meta mínima de inversión, ley por
  región, «valor neto disponible de inversión», pasos en lugar de códigos T). Las cifras no cambian.
- Corrida 13: entra un noveno recaudador de grandes superficies, **CEA** (sede fiscal en Atlántico, solo mango).
  Sus $293.947.653 salen de Atlántico y van a los departamentos de origen que reporta (paso CEA, hoja
  `Proyeccion_Recaudo_GS_C13`); Urabá se suma a Antioquia y los $216.025 con origen Bogotá se reparten con el
  SIPSA de frutas. El proyecto fitosanitario se reparte con los valores del 11-dic-2026 (mismo total). El total
  del recaudo y el valor neto no cambian; Atlántico baja $15,7 M en su proyección y suben Cesar, Magdalena y Sucre.
- Ningún departamento queda con valor disponible para invertir negativo. Ese valor ($2.070,7 M) está en
  Cundinamarca ($1.243,0 M), Antioquia, Arauca, Valle, Atlántico, Risaralda, Caquetá, Meta y Santander.
- La suma asignada es igual al valor neto disponible (diferencia menor a $1).
- Escenario del índice de equidad: **C7**.
- Parámetros de funcionamiento: `data/ParamFunc_6.xlsx` (incluye la reserva de $1.000 M).

---

## Contenido

1. [Problema](#problema)
2. [Del recaudo al valor neto disponible](#del-recaudo-al-valor-neto-disponible)
3. [Cómo se distribuye](#cómo-se-distribuye)
4. [Modelos](#modelos)
5. [Proyectos formulados y Plan Nacional](#proyectos-formulados-y-plan-nacional)
6. [Ejecución](#ejecución)
7. [Datos de entrada](#datos-de-entrada)
8. [Salidas](#salidas)
9. [Estructura del repositorio](#estructura-del-repositorio)
10. [Historial de corridas](#historial-de-corridas)
11. [Requisitos y pruebas](#requisitos-y-pruebas)

---

## Problema

El recaudo de la cuota de fomento hortifrutícola se concentra en las ciudades donde las grandes superficies
tienen su sede corporativa, principalmente Bogotá, Medellín y Barranquilla. Por eso el recaudo aparece generado
donde están las cajas de las cadenas y no donde se produce. Sin un criterio explícito de equidad, la reinversión
refuerza esa concentración.

El contrato de administración del Fondo obliga a formular un modelo de reinversión. El marco es el artículo 8
de la Ley 118 de 1994: al menos el 50 % de lo recaudado en cada región se reinvierte en esa misma región de
origen. El modelo trabaja con metodologías diferenciadas para frutas y para hortalizas, identifica el origen del
recaudo y se actualiza en cada vigencia.

---

## Del recaudo al valor neto disponible

El modelo no reparte el recaudo bruto sino el valor neto disponible para inversión:

```
(A) Meta de recaudo 2027                                        62.078.637.796
(B) + Otros ingresos (intereses de mora, financieros, otros)     1.882.286.757
(C) + Superávit                                                  5.994.392.107
(D) − Gastos de inversión UT y SyC                               5.169.311.789
(E) − Gastos de funcionamiento y cuota de administración        16.454.862.445
      E1 Gastos de funcionamiento                  4.859.778.269
      E2 Cuota de administración (10 %)            6.207.863.780
      E3 Gastos de funcionamiento del recaudo      5.387.220.396
(F) − Reserva del Fondo (no se reinvierte)                       1.000.000.000
─────────────────────────────────────────────────────────────────────────────
    Valor neto de inversión 2027 (A + B + C − D − E − F)        47.331.142.426
```

Fuente: `data/ParamFunc_6.xlsx`, hoja `Param_Func`. `src/config.py` la lee al iniciar y valida los totales con
una tolerancia de $1. La reserva (fila F) se lee aparte (`RESERVA_2027`): queda por fuera de la distribución.

---

## Cómo se distribuye

### 1. Corrección del recaudo de grandes superficies (variante C)

- Las grandes superficies recaudan **$9.365,9 millones** según su domicilio.
- De ellos, **$6.472,5 millones** tienen el origen documentado por producto y municipio, y se trasladan al
  departamento de origen. El resto permanece en la sede.
- Dentro del origen documentado, **$2.836,1 millones** aparecen con origen Bogotá, que corresponde a la
  intermediación mayorista. Ese valor se reparte entre los departamentos que abastecen Bogotá, según el SIPSA
  (promedio 2024-2025).
- La operación es de suma cero: el total nacional del recaudo no cambia.
- Bogotá se suma a Cundinamarca y Urabá a Antioquia.
- La corrección se aplicó una vez, en octubre de 2026. En cada corrida, el paso GS1 verifica que siga vigente.

### 2. Meta mínima de inversión

```
Meta mínima_d = 0,5 × Recaudo 2027 corregido_d / Recaudo 2027 total × Valor neto disponible
```

La meta mínima suma $41,2 millones menos que la mitad del valor neto. La razón es que San Andrés tiene recaudo
($108,2 millones) pero no hace parte del alcance del modelo, y esa parte pasa a la asignación adicional.

### 3. Cascada de distribución (T5)

| Etapa | Monto | Detalle |
|---|---:|---|
| Proyecto fitosanitario | 8.248.079.101 | Criterios técnicos propios (riesgo sanitario); reparto por departamento de `data/Fitosanitario_2027_C13.xlsx` |
| Proyectos específicos | 3.303.135.666 | Criterios técnicos propios (propuestas de los productores) |
| Plan Nacional (PNFH) | 35.779.927.659 | Única bolsa flexible |
| — cobertura de meta mínima | 13.588.257.459 | 18 departamentos necesitaron cobertura |
| — reparto por equidad | 22.191.670.200 | Promedio de los modelos Ridge y Random Forest |
| Otros / alianzas | 0 | En desuso |
| **Total** | **47.331.142.426** | |

- La proyección de inversión (meta mínima + asignación adicional) es el valor final de cada departamento y la
  referencia para ejecutar los recursos. El proyecto fitosanitario y los proyectos específicos se atienden dentro
  de la asignación del departamento donde se ejecutan. El Plan Nacional, con base en su inversión histórica
  promedio y en los casos de éxito de cada región, toma de la bolsa general los recursos que requiere.
- Ningún departamento queda por debajo de su meta mínima de inversión.
- No hay tope máximo por departamento.
- No hay objetivos de fomento especial activos.

### 4. Índice de equidad territorial (escenario C7)

```
Índice = 0,30·sProducción + 0,25·sAbastecimiento + 0,15·sFomento + 0,15·sIPM + 0,15·sInstitucional
```

- Los pesos no se fijaron de antemano: se probaron ocho escenarios. El C7 tuvo la mejor correlación con la
  inversión histórica y con el histórico promedio, y una de las distribuciones más equilibradas (menor Gini).
- El índice es una de las 19 variables de los modelos.
- La proyección no es proporcional al recaudo: por encima de la meta mínima manda el índice y los modelos, y la
  corrección de grandes superficies lleva recaudo de las sedes al origen. Por eso unos departamentos ganan
  participación frente a su valor neto disponible y otros la pierden.

### 5. Frutas y hortalizas

La posible inversión por línea se orienta con la participación de frutas y de hortalizas en el recaudo en origen
de cada departamento. En el total nacional da 78,5 % para frutas ($37.178 millones) y 21,5 % para hortalizas
($10.153 millones). Es una referencia para formular proyectos, no un monto obligatorio por línea.

El peso de frutas y hortalizas por producción (Tabla 13 del informe) se calcula con la producción EVA proyectada
a 2027; el peso por SIPSA se muestra solo como referencia.

**EVA:** la última publicada es 2025. El modelo proyecta la serie 2019-2025 a 2027 con Holt-Winters, que
amortigua saltos de un año (30 de 32 departamentos tuvieron algún cambio anual mayor al 20 % en hortalizas). En
campo se han encontrado diferencias con lo reportado; por eso la producción se combina con SIPSA (2026, corte a
septiembre), recaudo en origen y cobertura.

---

## Modelos

Los dos modelos estiman la **participación (share)** de cada departamento, no montos en pesos. La referencia es
la participación histórica en la inversión del FNFH 2017-2026, según los modelos de inversión aprobados por el
MADR. Se validan dejando un departamento por fuera (LOOCV, 26 pliegues). Los dos usan las mismas 19 variables:
16 con logaritmo y 3 recortadas (winsorización).

| | Ridge | Random Forest |
|---|---|---|
| Parámetros | α = 1,0; escalado por pliegue | 500 árboles; profundidad máx. 5; mín. 5 por hoja; semilla 42 |
| R² frente al histórico | 0,899 | 0,814 |
| Spearman | 0,945 | 0,922 |
| MAE (puntos porcentuales) | 0,64 | 0,82 |

- **Consistencia Ridge ↔ RF:** Pearson 0,899 y Spearman 0,931.
- **Promedio de los dos modelos frente a la inversión histórica:** correlación 0,904 (Spearman 0,937). El índice
  de la regla anterior da 0,813. El error medio del promedio es 0,86 p. p. y el del índice anterior 1,64 p. p.
- **Variables que más pesan:** productores atendidos, tanto el promedio 2017-2026 como la última vigencia.
  - En Random Forest, su importancia por permutación es 0,484 y 0,121.
  - En Ridge, sus coeficientes estandarizados son 0,500 (última vigencia) y 0,474 (promedio).

---

## Proyectos formulados y Plan Nacional

Paso E8 (`scripts/generar_tabla_proyectos_formulados.py`), con entrada `data/Proyectos_formulados_2027_C11.xlsx`
(copia del original con la distribución del Plan Nacional ajustada; el original queda intacto).

| Proyecto | Valor 2027 |
|---|---:|
| Plan Nacional | 33.438.912.780 |
| Fitosanitario | 8.248.079.101 |
| Promigas | 1.083.067.499 |
| Tanques Valle y Antioquia | 1.114.083.059 |
| Analdex | 702.000.000 |
| Tanques Cundinamarca | 506.124.160 |
| Aguacate Hass | 139.544.004 |
| Arándanos | 28.636.000 |
| **Total formulado** | **45.260.446.603** |

- **Plan Nacional:** el modelo le asigna $35.779,9 millones y el Plan ejecuta $33.438,9 millones con su propia
  distribución territorial (hoja `Plan_Nacional_pct`), construida a partir de su presencia en los territorios y de
  su base de productores atendidos, que replica el patrón histórico de inversión. Urabá se suma a Antioquia. Los
  departamentos donde el Plan no tiene presencia (Atlántico, Arauca y Caquetá) quedan en cero y su
  asignación se ejecuta con otros proyectos.
- **Ajuste del Plan (paso PN, regla de la Corrida 12):** a partir de la distribución original, los 17
  departamentos donde lo formulado supera la proyección ceden exactamente ese exceso ($6.633,1 millones).
  Cundinamarca recibe $3.697,3 millones y queda con $1.243,0 millones disponibles para invertir; el resto ($2.935,9 millones)
  va a Antioquia, Valle, Risaralda, Santander y Meta en proporción a su pendiente. Urabá conserva su porcentaje.
  El total del Plan no cambia. Detalle en la hoja `Suavizado` del archivo `_C11` (porcentajes con 12 decimales).
  En la Corrida 11 solo cedían parte del exceso, hasta que Cundinamarca formulara su meta mínima.
- **Valor disponible para invertir** (antes «por formular»): proyección menos total formulado en cada departamento
  (resta directa). Ningún departamento queda en negativo. En total suma $2.070.695.823: Cundinamarca $1.243,0 M,
  Antioquia $268,8 M, Arauca $136,3 M, Valle $111,7 M, Atlántico $104,5 M, Risaralda $98,2 M, Caquetá $89,5 M,
  Meta $12,5 M y Santander $6,2 M.
  En el informe la columna no va en las tablas por departamento; el detalle está en la nota de la Tabla 23.
- El histórico de inversión es una referencia para el modelo y no un mandato: el modelo se recalibra en cada
  vigencia con la inversión ejecutada.
- La hoja `Referencia interna` del archivo E8 es de uso interno.

---

## Ejecución

En Windows y PowerShell, desde la carpeta del proyecto:

```powershell
$env:PYTHONIOENCODING = 'utf-8'

python scripts\paso.py iniciar 14      # abre corridas\Corrida_14.xlsx
python scripts\paso.py todos           # corre los 29 pasos en orden
python scripts\paso.py lista           # estado de cada paso
python scripts\paso.py E8              # corre un solo paso
```

- **Un clic:** `EJECUTAR_MODELO.bat`. Crea su propio entorno virtual y corre `scripts/ejecutar_todo.py`, una
  corrida completa sin el tablero por pasos.
- **VS Code:** con F5 se puede elegir entre «Modelo: iniciar corrida nueva», «Modelo: ejecutar un paso» y
  «Modelo: generar informe Word».

### Los 29 pasos

| Grupo | Pasos | Qué hacen |
|---|---|---|
| Exclusión | GV | Saca a Guaviare y reparte su recaudo SIPSA entre los demás departamentos de origen (hoja `Proyeccion_Recaudo_GS_C12`) |
| Nuevo recaudador | CEA | Suma a CEA (sede Atlántico, mango): retira su recaudo de Atlántico y lo lleva al origen (hoja `Proyeccion_Recaudo_GS_C13`) |
| Grandes superficies | GS1–GS4 | Verifican que la corrección del recaudo siga vigente, sin volver a aplicarla |
| Domicilio | DOM | Genera el recaudo domicilio oficial (hoja GS_C13) |
| Preparación | P0–P2 | Proyección del recaudo en origen 2027, dataset base y escenarios del índice |
| Modelo | T1–T6 | Dataset de share, Ridge, Random Forest, contraste, cascada y entregable |
| Control | Q1 | Contraste contra la inversión histórica |
| Reportes | E0–E8 y PN | Evidencia, comparativos, tabla de inversión departamental (E7), ajuste del Plan Nacional sin negativos (PN) y proyectos formulados (E8) |
| Validación | Q2–Q3 | Verificación de resultados y 17 pruebas automáticas |

- Cada corrida queda registrada en `corridas/Corrida_N.xlsx`, con una hoja por paso y comparación con la corrida
  anterior.
- Si un Excel de entrada está abierto, el modelo lee una copia temporal (`src/excel_seguro.py`).

### Documentos de presentación (después de la corrida)

```powershell
python scripts\generar_informe_word.py      # insumos fijos en docs\historicos\insumos_word
python scripts\generar_tablas_presentacion.py
python scripts\generar_banco_preguntas.py
```

| Script | Archivos que produce en `entregables/` |
|---|---|
| `generar_informe_word.py` | `Informe_Modelo_Reinversion_FNFH_2027.docx` y `Tablas_informe_Modelo_Reinversion_FNFH_2027.xlsx` (todas las tablas del Word) |
| `generar_tablas_presentacion.py` | `Tablas_presentacion_Canva.xlsx` (hojas para pegar en Canva, incluida la D44A de totales) y `Tablas_presentacion_Canva.pptx` |
| `generar_banco_preguntas.py` | `Banco_preguntas_modelo_reinversion_2027.xlsx` (88 preguntas) |

---

## Datos de entrada

Todos están en `data/` y quedan fuera de git.

| Fuente | Serie | Uso |
|---|---|---|
| Recaudo domicilio (`RECAUDO_DOMICILIO_2021_2026.xlsx`) | 2021-2026 | Variable de los modelos y fuga neta |
| Recaudo origen (`RECAUDO_ORIGEN_2021_2026.xlsx`), por frutas y hortalizas | 2021-2026 | Proyección del recaudo en origen 2027 (MCO), variable de los modelos y orientación por línea |
| Proyección de recaudo 2027 (`Data_Parametros_2027.xlsx`, hoja `Proyeccion_Recaudo_GS_C13`: el paso GV arma la GS_C12 desde `GS_C` sin Guaviare y el paso CEA le suma a CEA) | 2027 | Base de la meta mínima |
| Recaudo de CEA por departamento de origen (`Recaudo_GS_CEA_2027.xlsx`) | 2027 | Corrección de grandes superficies del noveno recaudador (paso CEA) |
| Proyección CFH 2027 (grandes superficies) | 2027 | Corrección del recaudo de grandes superficies |
| Parámetros de funcionamiento (`ParamFunc_6.xlsx`) | 2027 | Valor neto disponible y reserva (F) |
| Reparto del fitosanitario (`Fitosanitario_2027_C13.xlsx`) | 2027 | Fitosanitario por departamento (valores 11-dic-2026, mismo total de $8.248.079.101) |
| EVA (`Area_Produccion_2019-2027.xlsx`), por frutas y hortalizas | 2019-2025, proyectada a 2027 | Seis variables de los modelos y componente de producción del índice |
| SIPSA (`Toneladas abastecidas ... (2018–2026).csv`), por frutas y hortalizas | 2018-2026 (2026 con corte a septiembre) | Tres variables de los modelos (año 2026) y reparto del origen Bogotá (2024-2025) |
| Productores atendidos y histórico de inversión (`Resumen_Inversion_2017_2026.xlsx`) | 2017-2026 | Referencia de los modelos y variables de cobertura |
| IPM departamental (DANE) | 2025 | Componente social del índice |
| Desempeño institucional | 2025 | Componente institucional del índice |
| Proyectos formulados (`Proyectos_formulados_2027_C11.xlsx`) | 2027 | Tabla de proyectos y Plan Nacional por departamento (porcentajes ajustados en el paso PN) |
| Respuesta del DANE a PQRS sobre regiones (radicado 202610035454) | 2026 | Soporte de la clasificación regional |

**Regiones:** en Colombia no existe una norma que delimite las regiones, y cada entidad usa la suya (respuesta
del DANE a PQRS de ASOHOFRUCOL, 2026). Por eso ASOHOFRUCOL puede adoptar su propia clasificación. El modelo usa
las seis regiones del DANE.

**San Andrés:** no recibe asignación porque no tiene histórico de inversión, productores atendidos ni
abastecimiento SIPSA, y tiene un régimen fiscal especial.
- El área de los productos sujetos a la cuota es de unas 153 ha, el 33 % del área sembrada del departamento
  (EVA 2025).
- La mayoría de sus productos gravados se producen en el interior del país y los reciben comercializadores de la
  industria hotelera y de turismo: su recaudo refleja sobre todo el consumo.
- Si presenta una solicitud, se evaluará su condición y podrá atenderse con parte del valor disponible para invertir.

**Chocó:** su recaudo domicilio es prácticamente cero, pero el recaudo en origen identifica $484,2 millones con
procedencia del Chocó en 2027. Con esa variable y las demás (producción, SIPSA, pobreza) el modelo le asigna
$234,6 millones; no depende solo del recaudo registrado en Urabá o Apartadó.

---

## Salidas

| Archivo | Contenido |
|---|---|
| `data/results/05_asignacion_final.xlsx` | Asignación 2027 por departamento, con el detalle por modelo |
| `data/results/07_validacion_modelo.xlsx` | Comparación con la inversión histórica (por departamento y por región) |
| `data/results/evidencia/t1_*` … `t6_*` | Evidencia de cada tarea (copias `_C7`) |
| `results/tabla_inversion_departamental_2027.xlsx` | E7: meta mínima + asignación adicional = proyección |
| `results/tabla_proyectos_formulados_2027.xlsx` | E8: proyectos, Plan Nacional, por formular, resumen por región y referencia interna |
| `corridas/Corrida_N.xlsx` | Tablero de cada corrida |
| `entregables/` | Informe Word, tablas del informe, tablas para la presentación y banco de preguntas |

---

## Estructura del repositorio

```
Modelo de reinversión/
├── data/                  Datos fuente y resultados del modelo (fuera de git)
│   ├── processed/         Datasets procesados
│   └── results/           05, 07, evidencia T1–T6, análisis GS
├── results/               Tablas E7/E8, comparativos, proyección de origen
├── corridas/              Corrida_N.xlsx (tablero por corrida)
├── entregables/           Informe Word, tablas, banco de preguntas
├── src/
│   ├── config.py          Parámetros oficiales y rutas (valor neto, meta mínima, 26 departamentos; EXCLUDED_SIN_RECAUDO)
│   ├── data_loader.py     Carga de fuentes
│   ├── wrangling.py       Variables, índice de equidad y consolidaciones
│   ├── parametros_2027.py Recaudo 2027, fitosanitario y proyectos (validación ±$1)
│   └── excel_seguro.py    Lectura y escritura cuando un Excel está abierto
├── scripts/
│   ├── paso.py            Orquestador paso a paso (iniciar, todos, lista, <paso>)
│   ├── preparar_dataset_share.py, modelo_ridge_share.py, modelo_rf_share.py,
│   │   contraste_share_vs_indice.py, aplicar_restricciones.py, generar_entregable_final.py   (T1–T6)
│   ├── generar_domicilio_oficial.py (DOM), proyectar_origen_2027.py (P0)
│   ├── generar_tabla_inversion_departamental.py (E7), suavizar_plan_nacional.py (PN), excluir_recaudo_sin_alcance.py (GV),
│   │   generar_tabla_proyectos_formulados.py (E8)
│   └── generar_informe_word.py, generar_tablas_presentacion.py, generar_banco_preguntas.py
├── tests/                 17 pruebas (invariantes legales y de datos)
├── docs/                  Documentación técnica e históricos
└── EJECUTAR_MODELO.bat    Corrida completa de un clic (ejecutar_todo.py)
```

---

## Historial de corridas

| Corrida | Fecha | Valor neto disponible | Cambio principal |
|---|---|---:|---|
| 5 | 9-nov-2026 | — | Primera corrida paso a paso y reproducible |
| 6 | 10-nov-2026 | 46.408.370.270 | Parámetros desde ParamFunc2; recaudo domicilio oficial ($62.079 M) |
| 7 | 19-nov-2026 | 46.271.503.489 | ParamFunc3 (ajuste de superávit y gastos) |
| 8 | 30-nov-2026 | 47.381.380.544 | ParamFunc_5; Plan Nacional por su propia distribución porcentual; nuevos proyectos |
| 9 | 4-dic-2026 | 47.381.380.544 | Ajustes de presentación (tablas ordenadas, posible inversión por línea) |
| 10 | 4-dic-2026 | 47.381.380.544 | Versión oficial; «Por formular» como saldo neto ($2.120,9 M) |
| 11 | 10-dic-2026 | 47.331.142.426 | ParamFunc_6 con reserva de $1.000 M; fitosanitario con nuevos porcentajes; Plan Nacional suavizado a favor de Cundinamarca; «Por formular» como resta directa ($2.070,7 M) |
| 12 | 11-dic-2026 | 47.331.142.426 | Sin Guaviare (26 departamentos; su recaudo SIPSA se reparte); Plan Nacional sin pendientes negativos (Cundinamarca $1.243,0 M por formular); informe con todas las tablas citadas, párrafos normativos y de formulación, «meta mínima de inversión» |
| 13 | 11-dic-2026 | 47.331.142.426 | Nuevo recaudador CEA (Atlántico, mango) llevado al origen (paso CEA); fitosanitario con los valores del 11-dic-2026; «valor disponible para invertir» y «asignación adicional (Fomento)» en el informe y las tablas |

**Antecedentes:**
- Antes de noviembre de 2026, el valor de referencia fue $44.084 millones y luego $45.236 millones (octubre).
- El primer planteamiento (escenario 1) usaba un índice S1 (producción 40 %, SIPSA 30 %, fomento 30 %). Los
  modelos Stacking, Random Forest y Ridge solo actuaban como auditores, y se probó también un modelo
  gravitacional. Se descartó porque los modelos repetían el índice y su ajuste era aparente.
- El detalle de esa etapa está en `docs/historicos/`, incluido el README anterior
  (`README_anterior_2026-11-08.md`).

---

## Requisitos y pruebas

- Las Corridas 10 y 11 se ejecutaron con Python 3.15, pandas 3.1, scikit-learn 1.9.1, openpyxl, python-docx y matplotlib.
- Con scikit-learn 1.9.1, el Random Forest da resultados levemente distintos a los de versiones anteriores.
- Los límites de versión de `requirements.txt` y `pyproject.toml` corresponden a una etapa anterior y deben
  actualizarse antes de instalar en un entorno nuevo.

```powershell
pip install -r requirements.txt
python scripts\run_tests.py      # 17 pruebas
```

## Licencia

MIT — ver [LICENSE](LICENSE).
