#!/usr/bin/env python
r"""Banco de preguntas técnicas del modelo de reinversión 2027 (para preparar la presentación).

Salida: entregables/Banco_preguntas_modelo_reinversion_2027.xlsx
Uso:    python scripts/generar_banco_preguntas.py
"""
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from src.config import (BOLSA_2027, FITO_2027_TOTAL, PROYECTOS_2027_TOTAL, RECAUDO_2027_TOTAL,  # noqa: E402
                        RESERVA_2027, N_DEPTOS_MODELO, leer_excel_seguro)

SALIDA = ROOT / "entregables" / "Banco_preguntas_modelo_reinversion_2027.xlsx"


def m(v):
    return "$" + f"{v / 1e6:,.1f}".replace(",", "§").replace(".", ",").replace("§", ".") + " millones"


# Cifras vigentes de la corrida (E8 y asignación final) para no dejar valores escritos a mano
_E8 = ROOT / "results" / "tabla_proyectos_formulados_2027.xlsx"
_e8 = leer_excel_seguro(_E8, sheet_name="Proyectos formulados").set_index("Departamento")
_reg = leer_excel_seguro(_E8, sheet_name="Resumen por región").set_index("Región")
_POR_FORMULAR = float(_e8.at["Total", "Por formular (resta directa)"])
_NEG = _e8.drop(index="Total")
_NEG = _NEG[_NEG["Por formular (resta directa)"] < -0.5]
_BOY = _e8.loc["BOYACA"]
_CUND = _e8.loc["CUNDINAMARCA"]
import pandas as _pd  # noqa: E402
_asig = _pd.read_csv(ROOT / "data" / "results" / "05_asignacion_final.csv").set_index("Departamento")
_CHOCO = _asig.loc["CHOCO"]
_EV = ROOT / "data" / "results" / "evidencia"
_MR = _pd.read_csv(_EV / "t2_metricas_ridge.csv").iloc[0]
_MF = _pd.read_csv(_EV / "t3_metricas_rf.csv").iloc[0]
_M4 = _pd.read_csv(_EV / "t4_metricas_contraste.csv").iloc[0]
_ND = N_DEPTOS_MODELO
_PEND = _e8.drop(index="Total")
_PEND = _PEND[_PEND["Por formular (resta directa)"] > 0.5].sort_values("Por formular (resta directa)", ascending=False)


def d3(x):
    return f"{x:.3f}".replace(".", ",")


P = [
    # (tema, pregunta, respuesta, paso)
    ("Recursos", "¿Cuánto dinero reparte el modelo?",
     f"El valor neto disponible 2027: {m(BOLSA_2027)}. Es la meta de recaudo más otros ingresos y superávit, menos gastos de "
     "inversión de las unidades técnicas, gastos de funcionamiento y cuota de administración"
     + (f", y menos una reserva de {m(RESERVA_2027)} que no se reinvierte." if RESERVA_2027 else "."), "Parámetros"),
    ("Recursos", f"¿Por qué no se reparte todo el recaudo ({m(RECAUDO_2027_TOTAL)})?",
     "Porque del recaudo bruto hay que descontar el funcionamiento, la cuota de administración y los gastos de las unidades "
     "técnicas, y sumar otros ingresos y superávit"
     + (f"; al final se separa la reserva de {m(RESERVA_2027)}" if RESERVA_2027 else "")
     + ". Solo el valor neto queda para inversión territorial.", "Parámetros"),
    ("Recursos", "¿Qué es la reserva de los parámetros de funcionamiento?",
     f"Un valor de {m(RESERVA_2027)} que se resta al final del cálculo del valor neto (fila F). Queda aparte, no se reinvierte "
     "y no entra en la distribución entre departamentos. Su soporte normativo se documenta con los párrafos de "
     "parámetros de funcionamiento del informe.", "Parámetros"),
    ("Ley", "¿Qué es la meta mínima de inversión?",
     "El 50 % de la participación de cada departamento en el valor neto disponible. La exige el artículo 8 de la Ley 118 de "
     "1994: no menos del 50 % de lo generado en una región se invierte en ella.", "T5"),
    ("Ley", f"¿Por qué la meta mínima es {50 * BOLSA_2027 / RECAUDO_2027_TOTAL:.1f} % del recaudo del departamento y no 50 %?".replace(".", ","),
     "Porque el 50 % se aplica sobre el valor neto disponible del departamento (su recaudo llevado a la proporción de la bolsa "
     f"neta, {m(BOLSA_2027)} de {m(RECAUDO_2027_TOTAL)}), no sobre el recaudo bruto.", "T5"),
    ("Asignación", "¿Qué es la asignación adicional (Fomento)?",
     "Lo que recibe el departamento por encima de su meta mínima. Se distribuye con los modelos de equidad (Ridge y Random "
     "Forest) junto con los programas sectoriales del Fondo.", "T5-T6"),
    ("Asignación", "¿Por qué en algunos departamentos la asignación adicional (Fomento) es mayor que lo que da el modelo?",
     "Porque el proyecto fitosanitario y los proyectos específicos se asignan con criterios técnicos propios (riesgo sanitario, propuestas "
     "de productores) y no por recaudo. Donde superan la meta mínima, ese valor se respeta.", "T5-T6"),
    ("Asignación", "¿Qué es el valor disponible para invertir?",
     f"La diferencia entre la proyección de inversión y los proyectos ya formulados. En total suma {m(_POR_FORMULAR)}: "
     "el valor neto disponible menos el total formulado.", "E8"),
    ("Asignación", "¿Qué departamentos tienen valor disponible para invertir?",
     f"{len(_PEND)} departamentos: " + ", ".join(f"{n.title()} ({m(v)})" for n, v in _PEND["Por formular (resta directa)"].items())
     + f". Suman {m(_POR_FORMULAR)}. En los demás los proyectos formulados cubren toda la proyección; ningún departamento "
     "queda en negativo.", "E8"),
    ("Asignación", "¿Por qué ya no hay departamentos con valor disponible para invertir negativo?",
     "Desde la Corrida 12, en los departamentos donde los proyectos formulados superaban la proyección se recortó el Plan "
     "Nacional exactamente en ese exceso. Ese valor pasó a Cundinamarca, hasta dejarle $1.243,0 millones disponibles para invertir, y el "
     "resto a los departamentos con Plan y pendiente positivo (Antioquia, Valle, Risaralda, Santander y Meta). El total del "
     "Plan no cambia.", "PN-E8"),
    ("Asignación", "¿Por qué la asignación no es proporcional al recaudo de cada departamento?",
     "Porque por encima de la meta mínima la asignación adicional (Fomento) sigue el índice de equidad y los modelos (producción 30 %, "
     "abastecimiento 25 %, fomento 15 %, pobreza 15 % e institucionalidad 15 %), y la corrección de grandes superficies traslada "
     "recaudo de las sedes al origen. Unos departamentos ganan participación frente a su valor neto disponible y otros la "
     "pierden; no es un error, es aplicar los mismos criterios a todos.", "T4-T6"),
    ("Asignación", "¿Cómo se ejecuta la proyección de inversión?",
     "La proyección es el valor final que el modelo asigna a cada departamento. Sobre esa asignación se atiende primero el "
     "proyecto fitosanitario y luego los proyectos específicos, que toman su valor del departamento donde se ejecutan. El Plan "
     "Nacional se ejecuta igual: con base en su inversión histórica promedio y sus casos de éxito, toma de la bolsa general los "
     "recursos que requiere. Todo queda dentro del valor neto disponible, se cumple la meta mínima y el saldo va a nuevos "
     "proyectos.", "T6-E8"),
    ("Datos", "¿Por qué se corrige el recaudo de grandes superficies?",
     "Porque las cadenas (ocho y, desde la Corrida 13, también CEA) pagan la cuota desde su sede (Bogotá, Medellín, Barranquilla) y no donde se produce. Sin corregir, "
     "la meta mínima y las variables de los modelos quedarían sesgadas por la sede fiscal.", "GS"),
    ("Datos", "¿Por qué grandes superficies muestra $9.659,9 millones y también $6.766,4 millones?",
     "$9.659,9 millones es lo que pagan según su sede (domicilio), incluidos los $293,9 millones de CEA. $6.766,4 millones es la parte con origen documentado por producto "
     "y municipio. Solo esa parte se traslada al origen; los $2.893 millones sin soporte se quedan en las sedes.", "GS"),
    ("Datos", "¿La corrección de grandes superficies cambia el total del recaudo?",
     "No. Es de suma cero: el total sigue siendo $62.078,6 millones; solo cambia cómo se reparte entre departamentos.", "GS"),
    ("Datos", "¿Qué se hace con el recaudo que las cadenas declaran con origen Bogotá?",
     "Los $2.836,3 millones (incluidos $216.025 de mango de CEA) se reparten entre los departamentos que abastecen las plazas mayoristas de Bogotá, según su "
     "participación en las toneladas del SIPSA (promedio 2024-2025). Bogotá no participa.", "GS"),
    ("Datos", "¿Qué es CEA y cómo entra al modelo?",
     "Es un noveno recaudador de grandes superficies, incorporado en la Corrida 13. Tiene sede fiscal en Atlántico y solo "
     "recauda mango (línea de frutas). Su recaudo proyectado 2027, $293.947.653, ya estaba dentro de la proyección de "
     "Atlántico; como reporta el origen por departamento, se retira de Atlántico y se lleva a los departamentos de origen "
     "(sobre todo Magdalena, Cesar, Bolívar y Sucre). Urabá se suma a Antioquia y los $216.025 con origen Bogotá se reparten "
     "con el SIPSA de frutas. El total nacional no cambia.", "CEA"),
    ("Datos", "¿Cuánto cambió la asignación con la entrada de CEA y el nuevo reparto fitosanitario?",
     "Poco y sin cambiar el total. Atlántico baja su meta mínima de inversión en $102,4 millones porque deja de contar el "
     "recaudo de CEA como propio; Cesar, Magdalena, Sucre y Bolívar la suben. En la proyección final los mayores cambios son "
     "Cesar (+$40,4 millones), Magdalena (+$26,2 millones), Tolima (−$23,3 millones) y Sucre (+$19,6 millones). El proyecto "
     "fitosanitario conserva su total de $8.248,1 millones con los valores por departamento enviados el 11-dic-2026.", "CEA-T5"),
    ("Datos", "¿Hay que correr la corrección de grandes superficies cada vez?",
     "No. Se aplicó una vez (octubre de 2026). En cada ejecución el modelo verifica que siga vigente; solo se rehace si cambia "
     "la proyección CFH.", "GS4"),
    ("Datos", "¿Por qué Guaviare ya no está en el modelo?",
     "No tiene recaudo por domicilio (hoja oficial en $0) ni inversión programada para 2027. Los $8,7 millones que tenía venían "
     "solo de la corrección de grandes superficies (su participación en el SIPSA de Bogotá). Desde la Corrida 12 sale del "
     "modelo y ese valor se reparte entre los demás departamentos de origen con las mismas participaciones del SIPSA; el total "
     "del recaudo no cambia. El informe lo incluye con Vichada, Guainía, Vaupés y Amazonas en la sección 6.3.", "GV"),
    ("Datos", "Si Chocó tampoco tiene recaudo por domicilio, ¿por qué sigue en el modelo y Guaviare no?",
     f"Porque Chocó tiene {m(_CHOCO['Recaudo_Origen_Antes'])} de recaudo en origen 2027, que muestra producción propia que se "
     "comercializa; el recaudo en origen de Guaviare es marginal (cerca de $1,5 millones) y no tiene inversión programada "
     "para 2027.", "GV"),
    ("Datos", "¿Por qué San Andrés no recibe asignación?",
     "No tiene histórico de inversión, productores ni abastecimiento SIPSA, y tiene régimen fiscal especial. Su recaudo sí "
     "cuenta en el total nacional.", "P1"),
    ("Datos", "¿Cómo se proyecta el recaudo en origen 2027?",
     "Con una tendencia lineal por mínimos cuadrados ordinarios (MCO) sobre 2021-2026. Si el R² es menor a 0,3 se usa el "
     "promedio de 2025-2026; nunca se aceptan valores negativos.", "P0"),
    ("Datos", "¿Qué es MCO (OLS)?",
     "Mínimos cuadrados ordinarios: el método que traza la recta que mejor se ajusta a los datos, minimizando la suma de los "
     "errores al cuadrado.", "P0"),
    ("Datos", "¿Cómo se unen las fuentes de datos?",
     "Con una llave de departamento normalizada (sin tildes, nombres unificados) y cruces tipo BUSCARV. Bogotá se suma a "
     f"Cundinamarca y Urabá a Antioquia; quedan {_ND} departamentos (Guaviare sale desde la Corrida 12).", "P1"),
    ("Datos", "¿Departamento y Depto_Clean son diferentes?",
     "No. Son la misma llave normalizada; una se usa durante el cruce y la otra queda en los archivos finales.", "P1"),
    ("Datos", "¿De dónde sale el recaudo domicilio que usan los modelos?",
     "De la misma proyección oficial de recaudo 2027 que define la meta mínima ($62.078,6 millones), para que todo parta de "
     "una sola fuente.", "DOM"),
    ("Datos", "¿Qué son el peso de frutas y el peso de hortalizas?",
     "La proporción de frutas y de hortalizas en el departamento (suman 1). Por producción: frutas ÷ (frutas + hortalizas); "
     "p. ej. Boyacá 0,28 frutas / 0,72 hortalizas, Meta 0,95 / 0,05. Describen la vocación productiva.", "T6"),
    ("Datos", "¿Con qué pesos se divide la inversión entre frutas y hortalizas?",
     "Con los pesos por recaudo en origen (cuota que generan frutas y hortalizas del departamento), como pide la minuta; no "
     f"con los de producción. Por eso Boyacá, {_asig.at['BOYACA', 'Peso_Hortalizas'] * 100:.0f} % hortalizas por producción, "
     f"orienta {m(_BOY['Posible inversión en frutas'])} a frutas y {m(_BOY['Posible inversión en hortalizas'])} a hortalizas. "
     "Es una referencia, no un monto obligatorio.", "T6"),
    ("Datos", "¿Por qué el peso final de frutas y hortalizas de la Tabla 13 es igual al de la producción?",
     "Porque el peso final se calcula con la producción EVA: producción de la línea dividida por la producción total. El peso "
     "por SIPSA se muestra como referencia; el abastecimiento ya entra como variable de los modelos y con 25 % en el índice.", "T6"),
    ("Datos", "¿Por qué se usan EVA proyectadas a 2027 y no el dato 2025?",
     "La última EVA publicada es 2025. El modelo proyecta la serie 2019-2025 a 2027 con suavizamiento exponencial con tendencia (método "
     "de Holt, sin componente estacional porque los datos son anuales), que amortigua saltos de un año: entre 2019 y 2025, "
     "30 de 32 departamentos tuvieron algún cambio anual mayor al 20 % en hortalizas (las frutas de Sucre caen 53,4 % de "
     "2024 a 2025). En campo se han encontrado cultivos que ya no están o que no aparecen en las EVA; "
     "por eso la producción se combina con SIPSA, recaudo en origen y cobertura.", "P1"),
    ("Datos", "¿Por qué Chocó recibe asignación si su recaudo domicilio es cero?",
     f"Porque el recaudo en origen identifica la procedencia de lo que se comercializa: Chocó tiene "
     f"{m(_CHOCO['Recaudo_Origen_Antes'])} de recaudo en origen 2027. Con eso y las demás variables (producción, SIPSA, "
     f"pobreza) recibe {m(_CHOCO['Total_Recibido'])}. No depende solo del recaudo de Urabá o Apartadó.", "T6"),
    ("Datos", "¿Qué diferencia hay entre producción (EVA) y abastecimiento (SIPSA)?",
     "Producción es lo que se cosecha en el departamento; SIPSA es lo que de esa producción llega a las plazas mayoristas. "
     "Puede producirse mucho y venderse poco en plazas (consumo local, exportación, industria).", "P1"),
    ("Índice", "¿Qué es el índice de equidad?",
     "Un indicador de 0 a 1 que combina producción (30 %), abastecimiento SIPSA (25 %), fomento territorial (15 %), pobreza "
     f"IPM (15 %) y desempeño institucional (15 %). Suma 1 entre los {_ND} departamentos.", "P2"),
    ("Índice", "¿Cómo se calcula el aporte de producción?",
     f"Producción total del departamento (frutas + hortalizas) dividida por la suma de los {_ND} departamentos, multiplicada por "
     "0,30.", "P2"),
    ("Índice", "¿Qué es el fomento territorial?",
     "El índice de fuga: cuánto recaudo genera la producción del departamento por encima de lo que se registra pagado en él "
     "(origen menos domicilio). Solo cuenta si es positivo.", "P2"),
    ("Índice", "¿Cómo entran el IPM y el desempeño institucional?",
     f"Se pegan por departamento (como BUSCARV) y se convierten en participación: valor del departamento entre la suma de los {_ND}. "
     "Más pobreza da más participación; más desempeño institucional también, porque premia la capacidad de ejecutar.", "P2"),
    ("Índice", "¿Por qué se eligió el escenario C7?",
     "Tiene la mejor correlación con la inversión real y el histórico, una distribución equilibrada (Gini bajo) e incluye "
     "pobreza e institucionalidad, que el escenario inicial S1 no tenía.", "P2"),
    ("Índice", "¿Qué es el coeficiente de Gini?",
     "Mide qué tan concentrado está un reparto, de 0 (todos reciben lo mismo) a 1 (uno solo recibe todo). Se usó para comparar "
     "los escenarios del índice: C7 baja la concentración de 0,48 (S1) a 0,33, un reparto más equilibrado.", "P2"),
    ("Índice", "¿Qué son el presupuesto legal, el presupuesto de equidad y Target_Inversion?",
     "Las dos mitades de la regla 50/50 anterior. Presupuesto legal = recaudo domicilio del departamento × 0,5. Presupuesto de "
     "equidad = la otra mitad del recaudo nacional repartida según el índice de equidad. Target_Inversion = la suma de ambos. "
     "No son la asignación final (no usan el valor neto ni descuentan Fito y Proyectos); son 3 de las 19 variables de los "
     "modelos.", "P1-P2"),
    ("Modelos", "¿Qué aprenden los modelos?",
     "El histórico de inversión del FNFH 2017-2026, es decir, cómo se distribuyeron los recursos según los modelos de inversión "
     "aprobados por el MADR en vigencias anteriores.", "T1"),
    ("Modelos", "¿Por qué se trabaja con participaciones y no con pesos?",
     "Porque los departamentos tienen tamaños muy distintos. En pesos dominarían los grandes; en porcentajes todos quedan en la "
     "misma escala.", "T1"),
    ("Modelos", "¿Qué es Ridge, en pocas palabras?",
     "Una regresión lineal que penaliza los coeficientes grandes para no depender de una sola variable cuando hay pocos datos y "
     "variables parecidas. Da una estimación estable.", "T2"),
    ("Modelos", "¿Qué es Random Forest, en pocas palabras?",
     "Un conjunto de 500 árboles de decisión, cada uno aprende reglas de una muestra distinta de los datos; la estimación es el "
     "promedio. Capta relaciones no lineales.", "T3"),
    ("Antecedentes", "¿Qué es el modelo de stacking (apilamiento)?",
     "Combina varios modelos: cada modelo base (Random Forest, Gradient Boosting y Ridge) hace su predicción y un modelo final "
     "aprende a mezclarlas. Es como un comité de expertos con un coordinador que pondera sus opiniones.", "Primer planteamiento"),
    ("Antecedentes", "¿Qué es Gradient Boosting?",
     "Árboles de decisión construidos en serie: cada árbol nuevo corrige los errores que dejaron los anteriores, y la "
     "predicción es la suma de todos.", "Primer planteamiento"),
    ("Antecedentes", "¿En qué se diferencian Random Forest y Gradient Boosting?",
     "Random Forest promedia muchos árboles independientes construidos en paralelo; Gradient Boosting encadena árboles que se "
     "corrigen uno a otro.", "Primer planteamiento"),
    ("Antecedentes", "¿Qué significa alpha = 10 en el Ridge del primer planteamiento?",
     "Es la fuerza del freno que impide depender de una sola variable. Con 10 el freno es fuerte; en el modelo vigente se usa "
     "alpha = 1.", "Primer planteamiento"),
    ("Antecedentes", "¿Qué significa «validación de cinco particiones»?",
     "Los datos se dividen en cinco grupos; el modelo se entrena con cuatro y se prueba con el quinto, rotando hasta usar los "
     "cinco como prueba.", "Primer planteamiento"),
    ("Antecedentes", "¿Por qué se descartó el stacking?",
     "Porque el reparto salía del índice y no de los modelos, los tres modelos daban casi lo mismo que el índice y se "
     "entrenaban contra él, lo que daba un ajuste aparente cercano a 1 sin valor de evidencia.", "Primer planteamiento"),
    ("Antecedentes", "En el descarte del primer planteamiento, ¿a qué «índice» se refiere?",
     "Al índice de equidad inicial S1 (producción 40 %, SIPSA 30 %, fomento 30 %). Con él se calculaba el reparto 50/50 "
     "(Target_Inversion) y luego los modelos se entrenaban para predecir ese mismo resultado: copiaban una fórmula ya "
     "conocida, por eso daban lo mismo que el índice y un R² cercano a 1 sin valor de evidencia. Hoy aprenden del histórico "
     "de inversión 2017-2026 y el índice C7 es solo una de sus 19 variables.", "Primer planteamiento"),
    ("Fórmulas", "¿Qué dice la fórmula de regresión lineal Y = β₀ + β₁X + ε?",
     "Es una recta: Y es lo que se predice, X el dato que se usa, β₀ el punto de partida (Y cuando X = 0), β₁ cuánto sube Y "
     "por cada unidad de X y ε lo que la recta no explica. Ej.: 0,5 % + 4 × (miles de productores).", "T2"),
    ("Fórmulas", "¿Qué dice la fórmula de Ridge que se minimiza?",
     "Suma dos partes y busca los coeficientes que la hagan mínima: el error promedio al cuadrado frente al histórico "
     "(«equivócate poco») y α por la suma de los coeficientes al cuadrado («no uses pesos exagerados»). wᵀx + b es la misma "
     "recta pero con 19 variables.", "T2"),
    ("Fórmulas", "¿Para qué sirve la multa α·Σw² con un ejemplo?",
     "Si área y producción dicen lo mismo, sin multa el modelo podría poner +10 a una y −8 a la otra (se compensan, pero es "
     "absurdo). Esa solución cuesta 10² + 8² = 164; poner +1 y +1 cuesta 2 y explica casi igual. El modelo elige pesos "
     "moderados y repartidos.", "T2"),
    ("Fórmulas", "¿Por qué se modela ln(target_share) y no la participación directa?",
     "Porque las participaciones son muy desiguales (Antioquia ≈ 11 %, Chocó ≈ 0,05 %). En logaritmo la distancia se achica "
     "(−2,2 frente a −7,5) y un error de «el doble» pesa igual en grandes y pequeños. Luego se devuelve a porcentaje y se "
     "reescala para que sume 1.", "T2"),
    ("Fórmulas", "¿Qué es alpha (α) y qué pasa si cambia?",
     "La fuerza de la multa. α = 0: regresión normal, con riesgo de pesos exagerados. α muy grande: todos los pesos tienden a "
     "0 y el modelo predice casi el promedio. El modelo usa α = 1, un punto medio.", "T2"),
    ("Fórmulas", "¿Qué hace el StandardScaler?",
     "Pone todas las variables en la misma escala (promedio 0, desviación 1) antes de entrenar. Así la multa es justa y no "
     "castiga a una variable solo por estar en toneladas en vez de en pesos.", "T2"),
    ("Fórmulas", "¿Qué es un árbol de decisión?",
     "Una cadena de preguntas de sí o no sobre las variables (p. ej. ¿productores > 800? ¿SIPSA > 100.000 t?) que termina en "
     "una hoja; la predicción es el promedio de los departamentos de esa hoja. Capta umbrales y combinaciones.", "T3"),
    ("Fórmulas", "¿Cómo predice el Random Forest (ŷ = promedio de los árboles)?",
     "Promedia lo que dicen sus 500 árboles. Cada árbol se entrena con una muestra distinta de departamentos (bagging) y "
     "variables al azar, así los errores individuales se compensan.", "T3"),
    ("Fórmulas", "¿Qué es bagging?",
     "Entrenar cada árbol con una muestra al azar con reemplazo de los datos (unos departamentos se repiten, otros quedan "
     "afuera) y promediar los resultados. Da estimaciones más estables.", "T3"),
    ("Fórmulas", "¿Qué significan max_depth = 5 y min_samples_leaf = 5?",
     "Máximo 5 preguntas seguidas por árbol y al menos 5 departamentos detrás de cada respuesta final. Es la «poda»: impide "
     "reglas a la medida de un solo departamento (sobreajuste). Cumple el papel del alpha en Ridge.", "T3"),
    ("Fórmulas", "¿Qué es random_state = 42?",
     "La semilla del azar: hace que el resultado sea idéntico cada vez que se corre, con la misma versión del software.", "T3"),
    ("Modelos", "¿Por qué usar Ridge y Random Forest juntos?",
     "Ridge capta relaciones proporcionales y suaves; Random Forest, umbrales y combinaciones. Coinciden bastante "
     "(correlación ≈ 0,90 entre sus estimaciones) y promediarlos da un resultado más estable y confiable.", "T4"),
    ("Fórmulas", "¿Qué significa «regularización L2»?",
     "Penalizar la suma de los coeficientes al cuadrado (Σw²). Es el tipo de freno que usa Ridge.", "T2"),
    ("Modelos", "¿Qué significa que la regularización deja «señales moderadas y generalizables»?",
     "Moderadas: ninguna variable recibe un peso exagerado; si varias dicen lo mismo, el peso se reparte. Generalizables: lo "
     f"aprendido sirve para casos que el modelo no vio (otro departamento u otro año) en vez de memorizar los {_ND} datos "
     f"(sobreajuste). Se comprueba con LOOCV: Ridge logra R² {d3(_MR['R2'])} estimando departamentos que no vio.", "T2"),
    ("Modelos", "¿Qué es el R²?",
     "Qué proporción de las diferencias entre departamentos explica el modelo, de 0 (nada, igual que usar el promedio) a 1 "
     f"(todo). Se mide contra el histórico de inversión 2017-2026: Ridge {d3(_MR['R2'])} ≈ reproduce el {_MR['R2'] * 100:.0f} % de "
     f"las diferencias; Random Forest {d3(_MF['R2'])}. Medido con LOOCV, es el acierto con departamentos no vistos. Contra la "
     f"inversión histórica, el promedio de los dos modelos tiene correlación {d3(_M4['corr_pearson_modelo_vs_real'])}. "
     "Ejemplo: si las horas de estudio predicen las notas con R² 0,70, explican el 70 % de las diferencias entre estudiantes; "
     "el 30 % restante depende de otros factores.",
     "T2-T3"),
    ("Modelos", "¿Qué es el sobreajuste?",
     "Cuando el modelo memoriza las particularidades y el ruido de los datos de entrenamiento: se ve perfecto con ellos pero "
     "falla con casos nuevos. La regularización y la poda de los árboles lo evitan.", "T2-T3"),
    ("Modelos", "¿Cuántas variables usan los modelos?",
     "19, las mismas en Ridge y Random Forest: producción (3), área (3), abastecimiento SIPSA (3), cobertura de productores (3), "
     "recaudo (3), presupuesto (3: legal, equidad y asignación 50/50) e índice de equidad (1). 16 van en logaritmo y 3 "
     "winsorizadas.", "T1-T3"),
    ("Modelos", "¿Qué es LOOCV?",
     f"Validación dejando uno por fuera: cada departamento se estima con un modelo entrenado solo con los otros {_ND - 1}, para que sus "
     "propios datos no influyan.", "T2-T3"),
    ("Modelos", "¿Cómo se leen error absoluto y razón estimación / real?",
     "Error absoluto: distancia entre lo estimado y lo real. Razón: estimado dividido por real; 1 es acierto, más de 1 sobreasigna "
     "y menos de 1 subasigna.", "T2-T3"),
    ("Modelos", "¿Qué es el coeficiente estandarizado del Ridge?",
     "El peso de cada variable en una escala común; positivo suma participación y negativo resta. Se lee por grupos porque las "
     "variables están correlacionadas.", "T2"),
    ("Modelos", "¿Qué es la importancia por permutación?",
     "Cuánto empeora el Random Forest si se desordenan los valores de una variable. La que más pesa es productores promedio "
     "2017-2026.", "T3"),
    ("Modelos", "¿Para qué sirve la tendencia de productores?",
     "Es la pendiente de productores atendidos 2017-2026. Le da al modelo la trayectoria del Fondo en cada territorio, no solo "
     "la foto de un año.", "T1-T3"),
    ("Modelos", "¿Qué son los valores atípicos y cómo se tratan?",
     "Valores muy alejados del resto (por IQR o z robusto). No se eliminan: se transforman con logaritmo o se recortan a "
     "límites razonables (winsorización).", "T1"),
    ("Modelos", "¿Cómo se combinan los dos modelos?",
     f"Promedio simple de las participaciones de Ridge y Random Forest. Ese promedio correlaciona "
     f"{d3(_M4['corr_pearson_modelo_vs_real'])} con la inversión histórica.", "T4"),
    ("Modelos", "¿Qué tan buenos son los modelos?",
     f"Ridge R² {d3(_MR['R2'])} (Spearman {d3(_MR['Spearman'])}); Random Forest R² {d3(_MF['R2'])} (Spearman "
     f"{d3(_MF['Spearman'])}). El consenso reduce a la mitad el error del índice anterior.", "T2-T4"),
    ("Cascada", "¿Qué pasó con el tope del 15 % por departamento?",
     "Se eliminó porque la meta mínima de inversión prima sobre cualquier tope.", "T5"),
    ("Cascada", "¿Por qué el fomento especial está en cero?",
     "Porque no hay departamentos con un monto especial fijado; el mecanismo existe y se activa si se define un objetivo. No "
     "es lo mismo que el fomento territorial del índice, que sí está activo.", "T5"),
    ("Validación", "¿Cómo se sabe que el resultado es correcto?",
     f"17 pruebas automáticas: {_ND} departamentos, participaciones que suman 1, total igual al valor neto, todos sobre la meta "
     "mínima y ningún rubro negativo.", "Q3"),
    ("Validación", "¿Se puede reproducir el resultado?",
     "Sí. El modelo corre 28 pasos en orden, registra cada uno y compara con la ejecución anterior. Las fuentes no se modifican; "
     "los cambios se agregan como versión nueva.", "Q2-Q3"),
    # ── Distribución del Plan Nacional (acordado el 30-nov / 1-dic-2026, Corrida 8) ──
    ("Plan Nacional", "¿Cómo se distribuye el Plan Nacional por departamento?",
     "Con la distribución porcentual del propio Plan, que refleja su presencia territorial, ajustada desde la Corrida 12: los "
     "departamentos donde lo formulado supera la proyección ceden exactamente ese exceso; Cundinamarca recibe hasta quedar con "
     f"{m(_CUND['Por formular (resta directa)'])} disponibles para invertir y el resto va a Antioquia, Valle, Risaralda, Santander y Meta, "
     "en proporción a su pendiente. Plan del departamento = % × $33.438,9 millones. Urabá se suma a Antioquia; Atlántico, "
     "Arauca y Caquetá quedan en cero porque el Plan "
     "no opera allí y su asignación se ejecuta con otros proyectos (fitosanitario, Analdex, alianzas).", "E8"),
    ("Plan Nacional", "Si el modelo asigna un valor, ¿por qué el Plan usa sus propios porcentajes?",
     "El modelo dice cuánto le corresponde a cada territorio en total; el Plan Nacional es uno de los instrumentos para "
     "ejecutarlo, junto con fitosanitario y los proyectos. El histórico es referencia, no mandato. Lo que la ley exige es la "
     f"meta mínima, y esa se cumple en los {_ND} departamentos y en las 6 regiones.", "E8"),
    ("Plan Nacional", "¿La distribución del Plan es arbitraria?",
     "No. Sus porcentajes coinciden en 0,95 (correlación) con la inversión real 2026: es la presencia operativa del Fondo, "
     "construida con productores atendidos y capacidad instalada.", "E8"),
    ("Plan Nacional", "¿Qué es el «valor disponible para invertir» de la tabla de proyectos?",
     f"La proyección de inversión menos los proyectos formulados en cada departamento; en total, {m(_POR_FORMULAR)} (valor neto "
     "menos formulado). Desde la Corrida 12 ningún departamento queda en negativo. En el informe la columna se quitó de las "
     "tablas por departamento y el detalle de lo pendiente va en la nota de la tabla de proyectos formulados. El detalle "
     "interno está en results\\tabla_proyectos_formulados_2027.xlsx.", "E8"),
    ("Plan Nacional", "¿Cuánto valor disponible para invertir queda en cada región?",
     "; ".join(f"{k.title()} {m(v)}" for k, v in _reg.drop(index="Total")["Pendiente por formular"].items())
     + ". Todas las regiones cumplen el 100 % de su meta mínima de inversión.", "E8"),
    ("Plan Nacional", "¿Por qué no se escogió repartir el Plan exactamente según el modelo?",
     "Se evaluaron tres opciones: A) porcentaje del Plan tal cual; B) porcentaje del Plan sin superar la proyección ni quedar bajo "
     "la meta; C) lo más cerca del Plan cumpliendo la meta. Hasta la Corrida 10 se usó A. En la Corrida 11 solo cedían parte de "
     "su exceso los departamentos con sobreinversión. Desde la Corrida 12 ceden todo el exceso, de modo que ningún departamento "
     "queda en negativo; Cundinamarca queda con $1.243,0 millones disponibles para invertir y el resto pasa a los departamentos con Plan y "
     "pendiente positivo.", "E8"),
    ("Plan Nacional", "¿Cómo se cierra la brecha entre el Plan y el modelo sin recortar donde ya hay presencia?",
     "1) Formular lo pendiente en Cundinamarca, Antioquia y Valle. 2) Transición gradual: mantener el Plan donde invierte por "
     "encima del modelo y dirigir su crecimiento a donde falta. 3) Dar al modelo datos de resultados (casos exitosos, "
     "productividad, ejecución). 4) Ponderar más el histórico reciente. El modelo se recalibra en cada vigencia con lo ejecutado.", "E8"),
    ("Plan Nacional", "¿El modelo terminará asignando igual que el Plan?",
     "No necesariamente, y no debe prometerse. Cada vigencia ejecutada entra al histórico y el modelo la incorpora, pero también "
     "pesa la equidad y la meta mínima por recaudo; por eso no copiará al Plan.", "E8"),
]


def main() -> int:
    wb = Workbook()
    ws = wb.active
    ws.title = "Banco de preguntas"
    cab = ["N.º", "Tema", "Pregunta", "Respuesta corta", "Paso del modelo"]
    ws.append(cab)
    for i, (t, q, r, p) in enumerate(P, 1):
        ws.append([i, t, q, r, p])
    verde = PatternFill("solid", fgColor="1E6B34")
    linea = Side(style="thin", color="00B050")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF", name="Arial")
        c.fill = verde
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for fila in ws.iter_rows(min_row=2):
        for c in fila:
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = Border(bottom=linea)
        fila[2].font = Font(name="Arial", size=10, bold=True)
    for col, a in zip("ABCDE", [6, 13, 45, 80, 14]):
        ws.column_dimensions[col].width = a
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    SALIDA.parent.mkdir(parents=True, exist_ok=True)
    wb.save(SALIDA)
    print(SALIDA, len(P), "preguntas")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
