"""
Modelo Ridge sobre el target de participación con LOOCV (Tarea T2).

Este script estima la participación porcentual (share) de inversión para los 27
departamentos del modelo a partir de variables objetivas (producción agrícola,
área cosechada, recaudo, presupuesto y número de productores).

Puntos clave de la metodología:
  1. Variables predictoras (features): Se utilizan 19 variables tratadas (16 con
     transformación logarítmica y 3 con límites winsorizados para acotar valores
     extremos). Se excluyen columnas originales y targets directos para no
     duplicar información.
  2. Target en escala logarítmica: Se modela log(target_share) para estabilizar la
     estimación en departamentos con participaciones pequeñas (como Chocó o Guaviare).
     Posteriormente, las predicciones se transforman con la función exponencial y
     se normalizan para que sumen exactamente 1.0 (100% de la bolsa asignable).
  3. Validación cruzada (LOOCV): Se entrena iterativamente dejando fuera un departamento
     por ciclo, ajustando el escalador únicamente con los 26 departamentos restantes para
     evitar fuga de información.
  4. Coeficientes estandarizados: Se ajusta un modelo Ridge final con los 27 departamentos
     del modelo para cuantificar qué variables guían la asignación y en qué dirección.
  5. Control del caso Chocó: Se verifica que la participación estimada no replique la
     sobrerrepresentación del modelo heredado (~12.4x) y se mantenga en niveles consistentes
     con su histórico.

Salidas generadas (carpeta data/results/evidencia/):
  - t2_loocv_ridge_por_depto.csv: Predicciones y errores por departamento vía LOOCV.
  - t2_metricas_ridge.csv: Métricas globales de ajuste (MAE, RMSE, R2, Spearman).
  - t2_coeficientes_ridge.csv: Coeficientes estandarizados ordenados por importancia.
  - t2_evidencia_choco.csv: Verificación del caso Chocó frente a su participación real.

Para detalles metodológicos adicionales, consultar la documentación en
`docs/documentacion_tecnica_modelo_reinversion.md`.
"""

from pathlib import Path

import numpy as np
import pandas as pd
from scipy.stats import spearmanr
from sklearn.linear_model import Ridge
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score
from sklearn.preprocessing import StandardScaler

# --- Rutas -------------------------------------------------------------
ROOT = Path(__file__).resolve().parents[1]
RUTA_ENTRADA = ROOT / "data/processed/dataset_share.csv"
RUTA_RESULTADOS = ROOT / "data/results/evidencia"
RUTA_POR_DEPTO = RUTA_RESULTADOS / "t2_loocv_ridge_por_depto.csv"
RUTA_METRICAS = RUTA_RESULTADOS / "t2_metricas_ridge.csv"
RUTA_COEFICIENTES = RUTA_RESULTADOS / "t2_coeficientes_ridge.csv"
RUTA_CHOCO = RUTA_RESULTADOS / "t2_evidencia_choco.csv"

# --- Parámetros del modelo ----------------------------------------------
ALPHA_RIDGE = 1.0
TOLERANCIA_SUMA = 1e-6
UMBRAL_CHOCO_ABSURDO = 5.0
SEMILLA = 42

# Lista explícita de 19 variables tratadas (16 con log1p y 3 winsorizadas).
# Se excluyen variables en escala bruta y columnas de target.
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
    """Evalúa el modelo Ridge mediante validación cruzada dejando uno fuera (LOOCV).

    Itera sobre los 27 departamentos del modelo. En cada pliegue ajusta el escalador
    StandardScaler y el estimador Ridge únicamente con los 26 departamentos de
    entrenamiento para prevenir fuga de información. Predice el logaritmo de la
    participación del departamento excluido y aplica la función exponencial.

    Args:
        datos (pd.DataFrame): Dataset con las variables explicativas por departamento.
        y (np.ndarray): Vector con el logaritmo de la participación objetivo (log-share).
        features (list[str]): Nombres de las columnas utilizadas como variables predictoras.

    Returns:
        np.ndarray: Vector de participaciones predichas en bruto (antes del reescalado a suma 1.0).
    """
    X = datos[features].values
    preds_log = np.empty(len(datos))
    n = len(datos)
    for i in range(n):
        mask_train = np.ones(n, dtype=bool)
        mask_train[i] = False
        scaler = StandardScaler()
        X_train = scaler.fit_transform(X[mask_train])
        X_test = scaler.transform(X[i : i + 1])
        modelo = Ridge(alpha=ALPHA_RIDGE, random_state=SEMILLA)
        modelo.fit(X_train, y[mask_train])
        preds_log[i] = modelo.predict(X_test)[0]
    return np.exp(preds_log)


def reescalar_proporcional(prediccion):
    """Ajusta proporcionalmente las participaciones predichas para que sumen 1.0.

    Normaliza las estimaciones dividiendo cada predicción entre la suma total del
    vector, garantizando que el total distribuido equivalga exactamente al 100% de
    la bolsa asignable.

    Args:
        prediccion (np.ndarray): Vector de participaciones predichas en escala bruta.

    Returns:
        np.ndarray: Vector de participaciones normalizadas cuya suma es igual a 1.0.
    """
    total = prediccion.sum()
    return prediccion / total


def calcular_metricas(y_real, y_pred):
    """Calcula métricas globales de error y correlación para las participaciones.

    Evalúa el error absoluto medio (MAE), la raíz del error cuadrático medio (RMSE),
    el coeficiente de determinación (R2) y el coeficiente de correlación por rangos
    de Spearman entre los valores reales y predichos.

    Args:
        y_real (np.ndarray | pd.Series): Valores observados o reales de participación.
        y_pred (np.ndarray | pd.Series): Valores de participación estimados por el modelo.

    Returns:
        dict[str, float]: Diccionario con las métricas calculadas y el tamaño de la muestra (n).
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
    """Entrena el modelo Ridge final con los 27 departamentos del modelo.

    Estandariza las variables predictoras (media cero, varianza unitaria) para que
    los coeficientes del modelo sean directamente comparables entre sí. La magnitud
    y signo de cada coeficiente reflejan el impacto de cada variable sobre el
    logaritmo de la participación predicha.

    Args:
        datos (pd.DataFrame): Dataset con las variables predictoras por departamento.
        y (np.ndarray): Vector con el logaritmo de la participación objetivo (log-share).
        features (list[str]): Nombres de las columnas predictoras.

    Returns:
        tuple[Ridge, StandardScaler]: Modelo Ridge entrenado y escalador ajustado.
    """
    X = datos[features].values.astype(float)
    scaler = StandardScaler()
    X_est = scaler.fit_transform(X)
    modelo = Ridge(alpha=ALPHA_RIDGE, random_state=SEMILLA)
    modelo.fit(X_est, y)
    return modelo, scaler


def construir_salidas(datos, preds_brutas, preds_reescaladas, y):
    """Construye y guarda en disco las tablas de resultados y evidencia de la Tarea T2.

    Genera y guarda en formato CSV los resultados detallados por departamento,
    las métricas globales de desempeño y el archivo de seguimiento del caso Chocó.

    Args:
        datos (pd.DataFrame): Dataset con los departamentos y participaciones de referencia.
        preds_brutas (np.ndarray): Predicciones brutas obtenidas mediante LOOCV.
        preds_reescaladas (np.ndarray): Predicciones normalizadas que suman 1.0.
        y (np.ndarray): Participación objetivo observada para evaluar métricas.

    Returns:
        tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]: DataFrames correspondientes a la
            tabla por departamento, métricas globales y evidencia de Chocó.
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
    ratio = choco["share_predicha_reescalada"] / choco["share_real"]
    nota = (
        "OK: ratio en rango razonable (0.5x-2x), no replica el 12.4x del indice S1 legacy"
        if 0.5 <= ratio <= 2.0
        else ("ATENCION: ratio fuera de 0.5x-2x" if ratio <= UMBRAL_CHOCO_ABSURDO else
              "ALARMA: ratio > 5x, requiere investigacion y ajuste")
    )
    evidencia_choco = pd.DataFrame(
        [
            {
                "Departamento": "CHOCO",
                "share_real": choco["share_real"],
                "share_predicha_reescalada": choco["share_predicha_reescalada"],
                "ratio_pred_real": ratio,
                "nota": nota,
            }
        ]
    )

    RUTA_RESULTADOS.mkdir(parents=True, exist_ok=True)
    tabla_depto[COLUMNAS_SALIDA_DEPTO].to_csv(RUTA_POR_DEPTO, index=False)
    metricas.to_csv(RUTA_METRICAS, index=False)
    evidencia_choco.to_csv(RUTA_CHOCO, index=False)
    return tabla_depto, metricas, evidencia_choco


def imprimir_resumen(metricas, coefs, choco, preds_reescaladas):
    """Muestra en consola un resumen ejecutivo de la evaluación del modelo Ridge.

    Presenta las métricas globales, las 5 variables más relevantes según sus
    coeficientes estandarizados, el comportamiento para el departamento de Chocó
    y la verificación de suma exacta a 1.0.

    Args:
        metricas (pd.Series | dict): Métricas globales del modelo (MAE, RMSE, R2, Spearman, n).
        coefs (pd.DataFrame): Coeficientes estandarizados ordenados por valor absoluto descendente.
        choco (pd.DataFrame): Registro con el seguimiento del caso Chocó.
        preds_reescaladas (np.ndarray): Vector de participaciones predichas normalizadas.

    Returns:
        None
    """
    print("=== T2 · Modelo Ridge sobre share con LOOCV ===")
    print(
        "Metricas globales (share reescalado): "
        f"MAE={metricas['MAE']:.5f} RMSE={metricas['RMSE']:.5f} "
        f"R2={metricas['R2']:.4f} Spearman={metricas['Spearman']:.4f} "
        f"n={metricas['n']}"
    )
    print()
    print("=== Top-5 variables por |coef| estandarizado (con signo) ===")
    for _, fila in coefs.head(5).iterrows():
        print(f"  {fila['Variable']:<30s} coef={fila['Coeficiente_Estandarizado']:>+10.4f}")
    print()
    print("=== Caso CHOCO (el que vigila la usuaria) ===")
    print(
        f"  share_real              : {choco['share_real'].iloc[0]:.5f} "
        f"({choco['share_real'].iloc[0]:.2%})"
    )
    print(
        f"  share_predicha (LOOCV)  : "
        f"{choco['share_predicha_reescalada'].iloc[0]:.5f} "
        f"({choco['share_predicha_reescalada'].iloc[0]:.2%})"
    )
    print(
        f"  ratio pred/real         : {choco['ratio_pred_real'].iloc[0]:.2f}x"
        f"  |  {choco['nota'].iloc[0]}"
    )
    print()
    print("=== Verificacion suma de shares reescalados ===")
    total = preds_reescaladas.sum()
    ok = abs(total - 1.0) < TOLERANCIA_SUMA
    print(f"  suma = {total:.12f} (debe ser 1.0) -> {'OK' if ok else 'FALLO'}")


def main():
    """Ejecuta el flujo completo de entrenamiento y evaluación del modelo Ridge (Tarea T2).

    Lee los datos procesados de los 27 departamentos del modelo, valida que existan
    todas las variables requeridas, ejecuta la validación cruzada (LOOCV), ajusta el
    modelo final, genera los archivos de evidencia en disco y verifica que las
    participaciones predichas sumen exactamente 1.0 (con margen menor a 1e-6 por redondeo).

    Returns:
        None

    Raises:
        ValueError: Si alguna de las variables requeridas no existe en `dataset_share.csv`.
        AssertionError: Si la suma de las participaciones normalizadas difiere de 1.0 por más de 1e-6.
    """
    datos = pd.read_csv(RUTA_ENTRADA)

    faltantes = [c for c in FEATURES if c not in datos.columns]
    if faltantes:
        raise ValueError(f"Features faltantes en dataset_share.csv: {faltantes}")

    y = np.log(datos["target_share_winsor"].to_numpy(dtype=float))

    # LOOCV con predicción en escala logarítmica y reescalado proporcional a suma 1.0.
    preds_brutas = entrenar_loocv(datos, y, FEATURES)
    preds_reescaladas = reescalar_proporcional(preds_brutas)

    # Coeficientes estandarizados del modelo final ajustado sobre los 27 departamentos del modelo.
    modelo_final, _ = entrenar_final(datos, y, FEATURES)
    coefs = pd.DataFrame(
        {
            "Variable": FEATURES,
            "Coeficiente_Estandarizado": modelo_final.coef_,
        }
    )
    coefs["|Coeficiente|"] = coefs["Coeficiente_Estandarizado"].abs()
    coefs = coefs.sort_values("|Coeficiente|", ascending=False).reset_index(drop=True)

    # Generación y almacenamiento de tablas de evidencia.
    tabla_depto, metricas, evidencia_choco = construir_salidas(
        datos, preds_brutas, preds_reescaladas, datos["target_share_winsor"].to_numpy()
    )
    coefs.to_csv(RUTA_COEFICIENTES, index=False)

    # Margen de tolerancia de 1e-6 para cubrir pequeñas diferencias por redondeo numérico.
    assert abs(preds_reescaladas.sum() - 1.0) < TOLERANCIA_SUMA, "shares no suman 1"
    ratio_choco = evidencia_choco["ratio_pred_real"].iloc[0]
    if ratio_choco > UMBRAL_CHOCO_ABSURDO:
        # Alerta en caso de anomalía severa (>5x frente al histórico) para documentar en la matriz de riesgos.
        print(f"ALARMA: ratio CHOCO={ratio_choco:.1f}x supera el umbral de {UMBRAL_CHOCO_ABSURDO:.0f}x")

    imprimir_resumen(metricas.iloc[0], coefs, evidencia_choco, preds_reescaladas)


if __name__ == "__main__":
    main()
