r"""Modelo Random Forest sobre el porcentaje de asignación (share) con validación LOOCV.

Corresponde a la Tarea T3 del modelo de inversión. Implementa un modelo de Random
Forest como segundo criterio independiente para contrastar con el modelo Ridge (Tarea T2).
Su objetivo es validar que las variables socioeconómicas y productivas guían la asignación
entre los 27 departamentos del modelo, confirmando consistencia sin importar la arquitectura
del algoritmo.

Puntos clave del modelo:
  1. Variables (features): Se utiliza el mismo conjunto de 19 variables tratadas que
     en la Tarea T2 (16 transformadas con logaritmo y 3 winsorizadas).
  2. Variable objetivo: log(target_share), comprimiendo la dispersión entre departamentos
     pequeños y grandes para evitar distorsiones. La predicción se revierte con la función
     exponencial y se reescala para que la suma total sea 1.0.
  3. Validación cruzada LOOCV: Deja fuera un departamento en cada iteración, entrenando con
     los 26 restantes para evaluar la capacidad de generalización sobre los 27 departamentos del modelo.
  4. Importancia por permutación: Mide la caída media en R2 al alterar los valores de cada variable,
     proporcionando una estimación confiable del aporte predictivo real.
  5. Consistencia con Ridge: Evalúa la concordancia entre las predicciones departamentales y los
     órdenes de importancia de variables mediante correlaciones de Pearson y Spearman.
  6. Control de casos sensibles: Verifica que la asignación estimada para departamentos con baja
     participación histórica (como Chocó) guarde proporción y no supere el umbral de alerta.

Archivos de salida generados en data/results/evidencia/:
  - t3_loocv_rf_por_depto.csv: Predicciones LOOCV por departamento (bruta y reescalada).
  - t3_metricas_rf.csv: Métricas globales del modelo (MAE, RMSE, R2, Spearman).
  - t3_importancia_permutacion.csv: Variables ordenadas por caída de R2 y su desviación estándar.
  - t3_consistencia_ridge_rf.csv: Comparación directa de predicciones entre Ridge y RF.
  - t3_correlaciones.csv: Coeficientes de correlación entre ambos modelos.
  - t3_evidencia_choco.csv: Caso de control para Chocó frente a la asignación real y Ridge.
"""

from pathlib import Path

import numpy as np
import pandas as pd
from scipy.stats import pearsonr, spearmanr
from sklearn.ensemble import RandomForestRegressor
from sklearn.inspection import permutation_importance
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score

# --- Rutas -------------------------------------------------------------
ROOT = Path(__file__).resolve().parents[1]
RUTA_ENTRADA = ROOT / "data/processed/dataset_share.csv"
RUTA_RESULTADOS = ROOT / "data/results/evidencia"
RUTA_RIDGE_LOOCV = RUTA_RESULTADOS / "t2_loocv_ridge_por_depto.csv"
RUTA_RIDGE_METRICAS = RUTA_RESULTADOS / "t2_metricas_ridge.csv"
RUTA_RIDGE_COEFICIENTES = RUTA_RESULTADOS / "t2_coeficientes_ridge.csv"
RUTA_POR_DEPTO = RUTA_RESULTADOS / "t3_loocv_rf_por_depto.csv"
RUTA_METRICAS = RUTA_RESULTADOS / "t3_metricas_rf.csv"
RUTA_IMPORTANCIA = RUTA_RESULTADOS / "t3_importancia_permutacion.csv"
RUTA_CONSISTENCIA = RUTA_RESULTADOS / "t3_consistencia_ridge_rf.csv"
RUTA_CORRELACIONES = RUTA_RESULTADOS / "t3_correlaciones.csv"
RUTA_CHOCO = RUTA_RESULTADOS / "t3_evidencia_choco.csv"

# --- Parametros ---------------------------------------------------------
N_ESTIMADORES = 500
MIN_SAMPLES_LEAF = 5
MAX_DEPTH = 5
N_REPEATS_PERMUTACION = 10
TOLERANCIA_SUMA = 1e-6
UMBRAL_CHOCO_ABSURDO = 5.0
SEMILLA = 42

# Lista explicita de features: identica a la de la T2. 16 log_ + 3 winsor_
# = 19 variables tratadas (se excluyen targets y columnas originales).
FEATURES = [
    "log_Produccion_EVAS",
    "log_Produccion_Frutas",
    "log_Produccion_Hortalizas",
    "log_Area_EVAS",
    "log_Area_Frutas",
    "log_Area_Hortalizas",
    "log_Volumen_SIPSA_Total",
    "log_SIPSA_Frutas",
    "log_SIPSA_Hortalizas",
    "log_Recaudo_Domicilio",
    "log_Recaudo_Origen_Antes",
    "log_Presupuesto_Legal",
    "log_Presupuesto_Equidad",
    "log_Target_Inversion",
    "log_Productores_2026",
    "log_Productores_Prom",
    "winsor_Indice_Equidad",
    "winsor_Fuga_Neta",
    "winsor_Productores_Tendencia",
]

COLUMNAS_SALIDA_DEPTO = [
    "Departamento",
    "share_real",
    "share_predicha_bruta",
    "share_predicha_reescalada",
    "error_abs",
    "error_rel",
    "ratio_pred_real",
]


def entrenar_loocv(datos, y, features):
    r"""Ejecuta validación cruzada dejando uno fuera (LOOCV) con Random Forest.

    Por cada departamento, entrena un bosque aleatorio con los 26 departamentos
    restantes sobre el logaritmo de la participación objetivo. Predice el valor del
    departamento excluido y transforma el resultado a la escala original mediante
    la función exponencial.

    Args:
        datos (pd.DataFrame): Tabla con los datos de los 27 departamentos del modelo.
        y (np.ndarray): Vector con el logaritmo de la participación objetivo.
        features (list[str]): Lista de las 19 variables predictoras a utilizar.

    Returns:
        np.ndarray: Vector de predicciones en escala original (antes de normalizar a 1.0).
    """
    X = datos[features].values
    preds_log = np.empty(len(datos))
    n = len(datos)
    for i in range(n):
        mask_train = np.ones(n, dtype=bool)
        mask_train[i] = False
        modelo = RandomForestRegressor(
            n_estimators=N_ESTIMADORES,
            min_samples_leaf=MIN_SAMPLES_LEAF,
            max_depth=MAX_DEPTH,
            n_jobs=-1,
            random_state=SEMILLA,
        )
        modelo.fit(X[mask_train], y[mask_train])
        preds_log[i] = modelo.predict(X[i : i + 1])[0]
    return np.exp(preds_log)


def reescalar_proporcional(prediccion):
    r"""Ajusta proporcionalmente las participaciones predichas para que sumen 1.0.

    Divide cada valor entre la suma total del vector de predicciones. Esto asegura
    que el presupuesto total se distribuya exactamente al 100% entre los 27
    departamentos del modelo.

    Args:
        prediccion (np.ndarray): Vector con las participaciones predichas sin normalizar.

    Returns:
        np.ndarray: Vector de participaciones ajustadas cuya suma total es igual a 1.0.
    """
    total = prediccion.sum()
    return prediccion / total


def calcular_metricas(y_real, y_pred):
    r"""Calcula métricas globales de evaluación entre participaciones reales y predichas.

    Obtiene el error absoluto medio (MAE), la raíz del error cuadrático medio (RMSE),
    el coeficiente de determinación (R2) y la correlación de rango de Spearman.

    Args:
        y_real (np.ndarray | pd.Series): Participaciones reales u observadas.
        y_pred (np.ndarray | pd.Series): Participaciones predichas por el modelo.

    Returns:
        dict[str, float | int]: Diccionario con las métricas calculadas (MAE, RMSE,
            R2, Spearman) y la cantidad de departamentos evaluados (n).
    """
    mae = mean_absolute_error(y_real, y_pred)
    rmse = float(np.sqrt(mean_squared_error(y_real, y_pred)))
    r2 = r2_score(y_real, y_pred)
    rho, _ = spearmanr(y_real, y_pred)
    return {
        "MAE": mae,
        "RMSE": rmse,
        "R2": r2,
        "Spearman": rho,
        "n": len(y_real),
    }


def entrenar_final(datos, y, features):
    r"""Entrena un modelo Random Forest final sobre los 27 departamentos del modelo.

    Ajusta el regresor con la totalidad de los datos para calcular posteriormente
    la importancia de variables mediante permutación.

    Args:
        datos (pd.DataFrame): Tabla con los datos de los 27 departamentos del modelo.
        y (np.ndarray): Vector con la variable objetivo en escala logarítmica.
        features (list[str]): Lista de las 19 variables predictoras utilizadas.

    Returns:
        tuple[RandomForestRegressor, np.ndarray, np.ndarray]: Tupla con el modelo
            entrenado, la matriz de variables X y el vector objetivo y.
    """
    X = datos[features].values
    modelo = RandomForestRegressor(
        n_estimators=N_ESTIMADORES,
        min_samples_leaf=MIN_SAMPLES_LEAF,
        max_depth=MAX_DEPTH,
        n_jobs=-1,
        random_state=SEMILLA,
    )
    modelo.fit(X, y)
    return modelo, X, y


def calcular_importancia_permutacion(modelo, X, y):
    r"""Calcula la importancia de cada variable mediante permutación aleatoria.

    Mide la pérdida en el puntaje R2 al desordenar los valores de cada variable
    10 veces sobre el conjunto completo. A diferencia de la importancia por impureza,
    este método no se sesga hacia variables continuas y refleja el aporte predictivo real.

    Args:
        modelo (RandomForestRegressor): Modelo Random Forest entrenado con todos los datos.
        X (np.ndarray): Matriz de características de los 27 departamentos del modelo.
        y (np.ndarray): Vector de valores reales de la variable objetivo.

    Returns:
        pd.DataFrame: Tabla ordenada de mayor a menor con el nombre de cada variable,
            su importancia media por permutación y su desviación estándar.
    """
    resultado = permutation_importance(
        modelo, X, y, n_repeats=N_REPEATS_PERMUTACION, random_state=SEMILLA,
        scoring="r2", n_jobs=-1,
    )
    importancia = pd.DataFrame(
        {
            "Variable": FEATURES,
            "Importancia_Permutacion": resultado.importances_mean,
            "std": resultado.importances_std,
        }
    )
    return importancia.sort_values(
        "Importancia_Permutacion", ascending=False
    ).reset_index(drop=True)


def calcular_consistencia(datos, preds_rf, y, importancia):
    r"""Evalúa la concordancia entre los modelos Ridge y Random Forest.

    Calcula la correlación lineal (Pearson) y de orden (Spearman) entre las predicciones
    LOOCV de ambos modelos. Además, calcula la correlación de Spearman entre los
    rankings de importancia de variables (coeficientes de Ridge vs. permutación de RF).

    Args:
        datos (pd.DataFrame): Tabla de datos que contiene la columna 'Departamento'.
        preds_rf (np.ndarray): Participaciones predichas por Random Forest reescaladas a 1.0.
        y (np.ndarray): Vector de participaciones reales u observadas.
        importancia (pd.DataFrame): Tabla con la importancia por permutación de Random Forest.

    Returns:
        tuple[pd.DataFrame, pd.DataFrame]: Tupla que contiene:
            - Tabla por departamento con valores reales, predicciones de Ridge y de RF.
            - Tabla con los coeficientes de correlación y sus valores p asociados.
    """
    ridge = pd.read_csv(RUTA_RIDGE_LOOCV)
    tabla = pd.DataFrame(
        {
            "Departamento": datos["Departamento"].to_numpy(),
            "share_real": y,
            "share_predicha_ridge": ridge["share_predicha_reescalada"].to_numpy(),
            "share_predicha_rf": preds_rf,
        }
    )
    tabla["diff_ridge_rf"] = tabla["share_predicha_ridge"] - tabla["share_predicha_rf"]

    pearson_pred, p_pearson = pearsonr(tabla["share_predicha_ridge"], preds_rf)
    spearman_pred, p_spearman = spearmanr(tabla["share_predicha_ridge"], preds_rf)

    ridge_coefs = pd.read_csv(RUTA_RIDGE_COEFICIENTES)
    ranking_ridge = ridge_coefs.set_index("Variable")["|Coeficiente|"]
    ranking_rf = importancia.set_index("Variable")["Importancia_Permutacion"]
    ranking_comun = ranking_ridge.index.intersection(ranking_rf.index)
    spearman_rankings, p_rankings = spearmanr(
        ranking_ridge[ranking_comun], ranking_rf[ranking_comun]
    )

    correlaciones = pd.DataFrame(
        [
            {"Metrica": "Pearson_predicciones", "Coeficiente": pearson_pred,
             "p_value": p_pearson},
            {"Metrica": "Spearman_predicciones", "Coeficiente": spearman_pred,
             "p_value": p_spearman},
            {"Metrica": "Spearman_ranking_importancia", "Coeficiente": spearman_rankings,
             "p_value": p_rankings},
        ]
    )
    return tabla, correlaciones


def construir_salidas(datos, preds_brutas, preds_reescaladas, y, tabla_consistencia,
                      correlaciones, importancia):
    r"""Genera y guarda los 6 archivos CSV con la evidencia de la Tarea T3.

    Consolida las tablas de resultados por departamento, las métricas globales,
    la importancia de variables, la consistencia con Ridge y la verificación
    del departamento de Chocó, guardándolas en 'data/results/evidencia/'.

    Args:
        datos (pd.DataFrame): Datos originales de los departamentos.
        preds_brutas (np.ndarray): Predicciones LOOCV antes de reescalar.
        preds_reescaladas (np.ndarray): Predicciones LOOCV ajustadas para sumar 1.0.
        y (np.ndarray): Vector de participaciones reales observadas.
        tabla_consistencia (pd.DataFrame): Tabla comparativa entre Ridge y Random Forest.
        correlaciones (pd.DataFrame): Métricas de correlación entre ambos modelos.
        importancia (pd.DataFrame): Tabla con la importancia de variables por permutación.

    Returns:
        tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]: Tupla con la tabla detallada
            por departamento, las métricas globales y la evidencia para Chocó.
    """
    datos = datos.copy()
    datos["share_predicha_bruta"] = preds_brutas
    datos["share_predicha_reescalada"] = preds_reescaladas

    tabla_depto = pd.DataFrame(
        {
            "Departamento": datos["Departamento"],
            "share_real": datos["share_real"],
            "share_predicha_bruta": datos["share_predicha_bruta"],
            "share_predicha_reescalada": datos["share_predicha_reescalada"],
            "error_abs": (datos["share_real"] - datos["share_predicha_reescalada"]).abs(),
            "error_rel": (
                (datos["share_real"] - datos["share_predicha_reescalada"]).abs()
                / datos["share_real"]
            ),
            "ratio_pred_real": datos["share_predicha_reescalada"] / datos["share_real"],
        }
    )

    metricas = pd.DataFrame([calcular_metricas(y, preds_reescaladas)])

    choco_idx = datos.index[datos["Departamento"] == "CHOCO"][0]
    choco = datos.loc[choco_idx]
    choco_real = choco["share_real"]
    choco_rf = choco["share_predicha_reescalada"]
    choco_ridge = tabla_consistencia.loc[
        tabla_consistencia["Departamento"] == "CHOCO", "share_predicha_ridge"
    ].iloc[0]
    ratio_rf = choco_rf / choco_real
    ratio_ridge = choco_ridge / choco_real

    if ratio_rf <= UMBRAL_CHOCO_ABSURDO:
        nota = (
            f"OK: ratio RF={ratio_rf:.2f}x en rango razonable (0.5x-2x) y "
            f"cercano al Ridge ({ratio_ridge:.2f}x); no replica el 12.4x del "
            f"indice S1 legacy"
            if 0.5 <= ratio_rf <= 2.0
            else f"ATENCION: ratio RF={ratio_rf:.2f}x fuera de 0.5x-2x pero bajo el umbral de {UMBRAL_CHOCO_ABSURDO:.0f}x"
        )
    else:
        nota = (
            f"ALARMA: ratio RF={ratio_rf:.2f}x supera el umbral de "
            f"{UMBRAL_CHOCO_ABSURDO:.0f}x, requiere ajuste de hiperparametros"
        )

    evidencia_choco = pd.DataFrame(
        [
            {
                "Departamento": "CHOCO",
                "share_real": choco_real,
                "share_predicha_ridge": choco_ridge,
                "ratio_ridge": ratio_ridge,
                "share_predicha_rf": choco_rf,
                "ratio_rf": ratio_rf,
                "nota": nota,
            }
        ]
    )

    RUTA_RESULTADOS.mkdir(parents=True, exist_ok=True)
    tabla_depto[COLUMNAS_SALIDA_DEPTO].to_csv(RUTA_POR_DEPTO, index=False)
    metricas.to_csv(RUTA_METRICAS, index=False)
    importancia.to_csv(RUTA_IMPORTANCIA, index=False)
    tabla_consistencia.to_csv(RUTA_CONSISTENCIA, index=False)
    correlaciones.to_csv(RUTA_CORRELACIONES, index=False)
    evidencia_choco.to_csv(RUTA_CHOCO, index=False)
    return tabla_depto, metricas, evidencia_choco


def imprimir_resumen(metricas_rf, metricas_ridge, importancia, correlaciones,
                     evidencia_choco, preds_brutas, preds_reescaladas, tabla_consistencia):
    r"""Imprime en consola el resumen ejecutivo con los resultados de la Tarea T3.

    Muestra las métricas de desempeño frente a Ridge, las 5 variables más
    influyentes, la correlación entre modelos, el caso de control de Chocó y la
    verificación de suma de participaciones.

    Args:
        metricas_rf (pd.Series): Métricas globales del modelo Random Forest.
        metricas_ridge (pd.Series): Métricas globales del modelo Ridge.
        importancia (pd.DataFrame): Tabla de importancia por permutación de variables.
        correlaciones (pd.DataFrame): Correlaciones entre Ridge y Random Forest.
        evidencia_choco (pd.DataFrame): Fila con el análisis de asignación para Chocó.
        preds_brutas (np.ndarray): Predicciones brutas de Random Forest.
        preds_reescaladas (np.ndarray): Predicciones reescaladas (suma igual a 1.0).
        tabla_consistencia (pd.DataFrame): Predicciones comparadas por departamento.

    Returns:
        None
    """
    print("=== T3 · Modelo Random Forest sobre share con LOOCV ===")
    print("Metricas globales (share reescalado), RF vs Ridge:")
    print(
        f"  {'MAE':<10s}{'RMSE':<12s}{'R2':<12s}{'Spearman':<12s}n"
    )
    print(
        f"  RF   {metricas_rf['MAE']:<10.5f}{metricas_rf['RMSE']:<12.5f}"
        f"{metricas_rf['R2']:<12.4f}{metricas_rf['Spearman']:<12.4f}{metricas_rf['n']}"
    )
    print(
        f"  Ridge{metricas_ridge['MAE']:<10.5f}{metricas_ridge['RMSE']:<12.5f}"
        f"{metricas_ridge['R2']:<12.4f}{metricas_ridge['Spearman']:<12.4f}{metricas_ridge['n']}"
    )
    print()
    print("=== Top-5 variables por importancia de permutacion (RF) ===")
    for _, fila in importancia.head(5).iterrows():
        print(
            f"  {fila['Variable']:<30s} imp={fila['Importancia_Permutacion']:>+10.5f} "
            f"(std={fila['std']:.5f})"
        )
    print()
    print("=== Consistencia Ridge <-> RF ===")
    for _, fila in correlaciones.iterrows():
        print(
            f"  {fila['Metrica']:<32s} coef={fila['Coeficiente']:>+8.4f} "
            f"p={fila['p_value']:.2e}"
        )
    print()
    print("=== Caso CHOCO (el que vigila la usuaria) ===")
    choco = evidencia_choco.iloc[0]
    print(f"  share_real              : {choco['share_real']:.5f} ({choco['share_real']:.2%})")
    print(
        f"  share_predicha RF (LOOCV): {choco['share_predicha_rf']:.5f} "
        f"({choco['share_predicha_rf']:.2%})  |  ratio {choco['ratio_rf']:.2f}x"
    )
    print(
        f"  share_predicha Ridge     : {choco['share_predicha_ridge']:.5f} "
        f"|  ratio {choco['ratio_ridge']:.2f}x"
    )
    print(f"  {choco['nota']}")
    print()
    print("=== Verificacion suma de shares reescalados ===")
    print(f"  antes del reescalado: {preds_brutas.sum():.6f}")
    total = preds_reescaladas.sum()
    ok = abs(total - 1.0) < TOLERANCIA_SUMA
    print(f"  despues (reescalado) : {total:.12f} (debe ser 1.0) -> {'OK' if ok else 'FALLO'}")


def main():
    r"""Ejecuta el flujo completo del modelo Random Forest (Tarea T3).

    Carga el conjunto de datos preparado, valida las variables requeridas, entrena
    el modelo mediante LOOCV, calcula la importancia de variables por permutación,
    evalúa la consistencia con el modelo Ridge y exporta los archivos de evidencia.

    Returns:
        None

    Raises:
        ValueError: Si faltan columnas requeridas en el archivo de datos de entrada.
        AssertionError: Si la suma de las participaciones predichas difiere de 1.0.
    """
    datos = pd.read_csv(RUTA_ENTRADA)

    # Validacion de que las features declaradas existen en el dataset.
    faltantes = [c for c in FEATURES if c not in datos.columns]
    if faltantes:
        raise ValueError(f"Features faltantes en dataset_share.csv: {faltantes}")

    y = np.log(datos["target_share_winsor"].to_numpy(dtype=float))

    # 1) LOOCV con prediccion bruta (log -> exp) y reescalado proporcional.
    preds_brutas = entrenar_loocv(datos, y, FEATURES)
    preds_reescaladas = reescalar_proporcional(preds_brutas)

    # 2) Importancia por permutacion: RF final con las 27 filas.
    modelo_final, X_final, y_final = entrenar_final(datos, y, FEATURES)
    importancia_permutacion = calcular_importancia_permutacion(
        modelo_final, X_final, y_final
    )

    # 3) Consistencia Ridge <-> RF.
    tabla_consistencia, correlaciones = calcular_consistencia(
        datos, preds_reescaladas, datos["target_share_winsor"].to_numpy(dtype=float),
        importancia_permutacion,
    )

    # 4) Salidas de evidencia.
    tabla_depto, metricas, evidencia_choco = construir_salidas(
        datos, preds_brutas, preds_reescaladas,
        datos["target_share_winsor"].to_numpy(dtype=float),
        tabla_consistencia, correlaciones, importancia_permutacion,
    )

    # Margen de redondeo: la suma debe ser 1.0 con tolerancia menor a 1e-6.
    assert abs(preds_reescaladas.sum() - 1.0) < TOLERANCIA_SUMA, "shares no suman 1"
    ratio_choco = evidencia_choco["ratio_rf"].iloc[0]
    if ratio_choco > UMBRAL_CHOCO_ABSURDO:
        print(
            f"ALARMA: ratio CHOCO={ratio_choco:.1f}x supera el umbral de "
            f"{UMBRAL_CHOCO_ABSURDO:.0f}x; ajustar min_samples_leaf / max_depth"
        )

    metricas_ridge = pd.read_csv(RUTA_RIDGE_METRICAS).iloc[0]
    imprimir_resumen(
        metricas.iloc[0], metricas_ridge, importancia_permutacion,
        correlaciones, evidencia_choco, preds_brutas, preds_reescaladas,
        tabla_consistencia,
    )


if __name__ == "__main__":
    main()
