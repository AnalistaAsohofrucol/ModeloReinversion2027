r"""Evaluación de poda del Random Forest para controlar sobreajuste mediante búsqueda en cuadrícula.

Explora combinaciones de profundidad máxima (`max_depth`) y muestras mínimas por hoja (`min_samples_leaf`)
mediante validación cruzada dejando uno fuera (LOOCV) sobre los 27 departamentos del modelo.

Para cada combinación de hiperparámetros se evalúan:
  1. Desempeño predictivo del Random Forest (MAE, RMSE, R2 y correlación de orden de Spearman vs. real).
  2. Consistencia con el modelo lineal Ridge de referencia (correlaciones de Pearson y Spearman entre predicciones).
  3. Control de casos sensibles (ratio entre el share asignado y el share real en Chocó para ambos modelos).
  4. Estabilidad estructural (las tres variables más influyentes según importancia por permutación).

Los resultados consolidados permiten elegir la configuración que equilibra capacidad explicativa,
control de sobreajuste y concordancia con el modelo Ridge.

Salida:
  - data/results/evidencia/rf_podado_evaluacion.csv: Tabla comparativa de todas las combinaciones evaluadas.
"""

from pathlib import Path

import numpy as np
import pandas as pd
from scipy.stats import pearsonr, spearmanr
from sklearn.ensemble import RandomForestRegressor
from sklearn.inspection import permutation_importance
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score

# Rutas del proyecto
ROOT = Path(__file__).resolve().parents[1]
RUTA_ENTRADA = ROOT / "data/processed/dataset_share.csv"
RUTA_RIDGE_LOOCV = ROOT / "data/results/evidencia/t2_loocv_ridge_por_depto.csv"
RUTA_SALIDA = ROOT / "data/results/evidencia/rf_podado_evaluacion.csv"

# Hiperparámetros fijos del ensamble
N_ESTIMADORES = 500
SEMILLA = 42
N_REPEATS_PERMUTACION = 10

# Cuadrícula de hiperparámetros a evaluar
MAX_DEPTH_GRID = [3, 5, 7, 10, None]
MIN_SAMPLES_LEAF_GRID = [2, 5, 10]

# Mismas 19 variables explicativas utilizadas en modelo_rf_share.py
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


def entrenar_loocv(datos, y, features, max_depth, min_samples_leaf):
    """Ejecuta validación cruzada dejando uno fuera (LOOCV) para una combinación de hiperparámetros.

    Entrena el modelo n veces (dejando fuera un departamento en cada pliegue) sobre la
    variable en escala logarítmica y devuelve las predicciones transformadas a la escala original.

    Args:
        datos (pd.DataFrame): Conjunto de datos con los registros departamentales.
        y (np.ndarray): Vector con la variable objetivo en escala logarítmica (log_target_share).
        features (list of str): Lista con los nombres de las variables explicativas.
        max_depth (int or None): Límite de profundidad de cada árbol de decisión.
        min_samples_leaf (int): Cantidad mínima de muestras requeridas en cada nodo hoja.

    Returns:
        np.ndarray: Vector de predicciones en escala original (aplicando exponencial).
    """
    X = datos[features].values
    n = len(datos)
    preds_log = np.empty(n)
    for i in range(n):
        mask_train = np.ones(n, dtype=bool)
        mask_train[i] = False
        modelo = RandomForestRegressor(
            n_estimators=N_ESTIMADORES,
            min_samples_leaf=min_samples_leaf,
            max_depth=max_depth,
            n_jobs=-1,
            random_state=SEMILLA,
        )
        modelo.fit(X[mask_train], y[mask_train])
        preds_log[i] = modelo.predict(X[i : i + 1])[0]
    return np.exp(preds_log)


def reescalar_proporcional(prediccion):
    """Ajusta proporcionalmente las predicciones para que sumen exactamente 1.0 (100%).

    Args:
        prediccion (np.ndarray): Vector de participaciones predichas antes del ajuste.

    Returns:
        np.ndarray: Vector normalizado donde la suma de todas las participaciones es 1.0.
    """
    return prediccion / prediccion.sum()


def calcular_metricas(y_real, y_pred):
    """Calcula métricas globales de evaluación entre los valores reales y predichos.

    Args:
        y_real (np.ndarray): Valores reales de participación (share) departamental.
        y_pred (np.ndarray): Valores predichos de participación reescalados a suma 1.0.

    Returns:
        dict: Diccionario con las siguientes métricas de desempeño:
            - 'MAE': Error absoluto medio (desvío promedio en puntos de share).
            - 'RMSE': Raíz del error cuadrático medio (penalización a errores grandes).
            - 'R2': Coeficiente de determinación sobre la varianza del share.
            - 'Spearman': Coeficiente de correlación de orden de Spearman.
    """
    return {
        "MAE": mean_absolute_error(y_real, y_pred),
        "RMSE": float(np.sqrt(mean_squared_error(y_real, y_pred))),
        "R2": r2_score(y_real, y_pred),
        "Spearman": float(spearmanr(y_real, y_pred)[0]),
    }


def evaluar_combinacion(datos, y_log, y_real, ridge, max_depth, min_samples_leaf):
    """Evalúa una configuración de poda con LOOCV, consistencia con Ridge e importancia de variables.

    Args:
        datos (pd.DataFrame): Conjunto de datos con los 27 departamentos del modelo y sus variables.
        y_log (np.ndarray): Variable objetivo en escala logarítmica para el entrenamiento.
        y_real (np.ndarray): Participación (share) real departamental para cálculo de métricas.
        ridge (pd.DataFrame): Predicciones LOOCV del modelo Ridge de referencia por departamento.
        max_depth (int or None): Profundidad máxima de los árboles evaluada.
        min_samples_leaf (int): Mínimo de muestras por hoja evaluado.

    Returns:
        dict: Resumen con hiperparámetros, métricas de error, correlación con Ridge,
            ratio de Chocó e importancia de las 3 variables más relevantes.
    """
    preds_brutas = entrenar_loocv(datos, y_log, FEATURES, max_depth, min_samples_leaf)
    preds_reescaladas = reescalar_proporcional(preds_brutas)

    metricas = calcular_metricas(y_real, preds_reescaladas)

    # Consistencia entre predicciones de Ridge y Random Forest
    pearson_pred, _ = pearsonr(ridge["share_predicha_reescalada"], preds_reescaladas)
    spearman_pred, _ = spearmanr(ridge["share_predicha_reescalada"], preds_reescaladas)

    # Ratio de asignación para Chocó (caso de control)
    choco_idx = datos.index[datos["Departamento"] == "CHOCO"][0]
    choco_real = y_real[choco_idx]
    choco_rf = preds_reescaladas[choco_idx]
    choco_ridge = ridge.loc[ridge["Departamento"] == "CHOCO", "share_predicha_reescalada"].iloc[0]

    # Importancia por permutación entrenando con los 27 departamentos del modelo
    X = datos[FEATURES].values
    modelo_final = RandomForestRegressor(
        n_estimators=N_ESTIMADORES,
        min_samples_leaf=min_samples_leaf,
        max_depth=max_depth,
        n_jobs=-1,
        random_state=SEMILLA,
    )
    modelo_final.fit(X, y_log)
    imp = permutation_importance(
        modelo_final, X, y_log, n_repeats=N_REPEATS_PERMUTACION,
        random_state=SEMILLA, scoring="r2", n_jobs=-1,
    )
    importancia = pd.DataFrame({
        "Variable": FEATURES,
        "Importancia": imp.importances_mean,
    }).sort_values("Importancia", ascending=False)
    top3 = ", ".join(importancia.head(3)["Variable"].tolist())

    return {
        "max_depth": str(max_depth),
        "min_samples_leaf": min_samples_leaf,
        **metricas,
        "Pearson_Ridge_RF": pearson_pred,
        "Spearman_Ridge_RF": spearman_pred,
        "Choco_ratio_RF": choco_rf / choco_real,
        "Choco_ratio_Ridge": choco_ridge / choco_real,
        "Top3_importancia": top3,
    }


def main():
    """Ejecuta la búsqueda en cuadrícula de poda para Random Forest y guarda la evidencia comparativa.

    Recorre las combinaciones de `max_depth` y `min_samples_leaf`, calcula las métricas de
    LOOCV y consistencia con Ridge, exporta el archivo CSV con los resultados y muestra en
    consola los ordenamientos principales por MAE y R2.
    """
    datos = pd.read_csv(RUTA_ENTRADA, encoding="utf-8-sig")
    y_log = np.log(datos["target_share_winsor"].to_numpy(dtype=float))
    y = datos["target_share_winsor"].to_numpy(dtype=float)
    ridge = pd.read_csv(RUTA_RIDGE_LOOCV, encoding="utf-8-sig")

    resultados = []
    total = len(MAX_DEPTH_GRID) * len(MIN_SAMPLES_LEAF_GRID)
    print(f"=== Evaluacion de poda del Random Forest ({total} combinaciones) ===\n")

    for max_depth in MAX_DEPTH_GRID:
        for min_samples_leaf in MIN_SAMPLES_LEAF_GRID:
            print(f"Probando: max_depth={max_depth}, min_samples_leaf={min_samples_leaf} ...")
            res = evaluar_combinacion(datos, y_log, y, ridge, max_depth, min_samples_leaf)
            resultados.append(res)

    df_resultados = pd.DataFrame(resultados)
    RUTA_SALIDA.parent.mkdir(parents=True, exist_ok=True)
    df_resultados.to_csv(RUTA_SALIDA, index=False, encoding="utf-8-sig")

    print("\n=== Resumen ordenado por MAE (menor es mejor) ===")
    print(df_resultados.sort_values("MAE").to_string(index=False))

    print("\n=== Resumen ordenado por R2 (mayor es mejor) ===")
    print(df_resultados.sort_values("R2", ascending=False).to_string(index=False))

    print(f"\nResultados guardados en: {RUTA_SALIDA}")


if __name__ == "__main__":
    main()
