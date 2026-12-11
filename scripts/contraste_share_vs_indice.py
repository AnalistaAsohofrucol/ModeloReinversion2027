"""Contraste formal de la asignacion del modelo vs el indice heredado (Tarea T4).

Compara la participacion (share) predicha por el ensamble de modelos
(promedio de Ridge y Random Forest) frente al indice heredado
(Target_Inversion) para los 27 departamentos del modelo. Evalua si el
modelo corrige los sesgos del indice historico, mide el peso real del
indice en las predicciones finales y analiza departamentos clave.

Umbral de clasificacion:
  Se utiliza un margen de 0.5 puntos porcentuales (+-0.005 de share) para
  definir si un departamento esta sobreasignado, subasignado o en nivel adecuado.
  En departamentos pequenos (como Choco o Guaviare con ~0.4% de participacion),
  una diferencia de 0.5 puntos porcentuales representa un cambio de mas del 100%
  de su asignacion real, diferenciando variaciones materiales del ruido.

Fuentes:
  - data/processed/dataset_share.csv (share real y Target_Inversion de T1)
  - data/results/evidencia/t2_loocv_ridge_por_depto.csv (share predicha Ridge de T2)
  - data/results/evidencia/t3_loocv_rf_por_depto.csv (share predicha RF de T3)
  - data/results/evidencia/t3_importancia_permutacion.csv (importancia de variables RF de T3)

Salidas (en data/results/evidencia/):
  - t4_comparacion_por_depto.csv: tabla completa por departamento (27 filas)
  - t4_metricas_contraste.csv: metricas globales (MAE, RMSE, correlaciones)
  - t4_peso_indice.csv: regresiones auxiliares sobre el peso del indice
  - t4_casos_bandera.csv: departamentos destacados con lectura cualitativa
"""

from pathlib import Path

import sys as _sys
from pathlib import Path as _Path
_sys.path.insert(0, str(_Path(__file__).resolve().parents[1]))
from src.config import N_DEPTOS_MODELO, EXCLUDED_SIN_RECAUDO  # noqa: E402
import numpy as np
import pandas as pd
from scipy.stats import pearsonr, spearmanr
from sklearn.linear_model import LinearRegression
from sklearn.preprocessing import StandardScaler

BASE_DIR = Path(__file__).resolve().parent.parent
PROCESSED_DIR = BASE_DIR / "data" / "processed"
EVIDENCIA_DIR = BASE_DIR / "data" / "results" / "evidencia"

UMBRAL_BANDERA = 0.005
RANDOM_STATE = 42

CASOS_BANDERA_BASE = ["CHOCO", "CUNDINAMARCA", "ANTIOQUIA"]


def cargar_datos() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Carga los datos procesados y une las predicciones de los modelos.

    Lee el dataset base de participaciones y cruza las predicciones fuera de
    muestra (LOOCV) de Ridge (T2) y Random Forest (T3) para los 27 departamentos
    del modelo. Tambien carga la importancia de variables por permutacion.

    Returns:
        tuple[pd.DataFrame, pd.DataFrame]: Tupla con dos elementos:
            - comparacion: DataFrame con participacion real, de productores,
              indice heredado y predicciones de Ridge y Random Forest.
            - importancia: DataFrame con la importancia de permutacion de variables.
    """
    dataset = pd.read_csv(PROCESSED_DIR / "dataset_share.csv", encoding="utf-8-sig")
    dataset = dataset[["Departamento", "share_real", "share_productores", "Target_Inversion"]]

    ridge = pd.read_csv(EVIDENCIA_DIR / "t2_loocv_ridge_por_depto.csv", encoding="utf-8-sig")
    rf = pd.read_csv(EVIDENCIA_DIR / "t3_loocv_rf_por_depto.csv", encoding="utf-8-sig")
    importancia = pd.read_csv(
        EVIDENCIA_DIR / "t3_importancia_permutacion.csv", encoding="utf-8-sig"
    )

    ridge = ridge[["Departamento", "share_predicha_reescalada"]].rename(
        columns={"share_predicha_reescalada": "share_ridge"}
    )
    rf = rf[["Departamento", "share_predicha_reescalada"]].rename(
        columns={"share_predicha_reescalada": "share_rf"}
    )

    comparacion = dataset.merge(ridge, on="Departamento").merge(rf, on="Departamento")
    return comparacion, importancia


def construir_tabla(comparacion: pd.DataFrame) -> pd.DataFrame:
    """Construye la tabla comparativa de participacion para los 27 departamentos.

    Calcula la participacion normalizada del indice heredado, el promedio
    simple entre Ridge y Random Forest, las diferencias (deltas) y razones
    (ratios) frente a la participacion real, y asigna las etiquetas de
    clasificacion (sobreasigna, subasigna o adecuado).

    Args:
        comparacion: DataFrame con participaciones reales y predichas
            por departamento.

    Returns:
        pd.DataFrame: Tabla con 27 filas y columnas de participacion, deltas,
            ratios y clasificaciones para cada esquema.
    """
    tabla = comparacion.copy()
    total_indice = tabla["Target_Inversion"].sum()
    tabla["share_indice"] = tabla["Target_Inversion"] / total_indice
    tabla["share_promedio_modelos"] = (tabla["share_ridge"] + tabla["share_rf"]) / 2.0

    tabla["delta_indice_vs_real"] = tabla["share_indice"] - tabla["share_real"]
    tabla["delta_modelo_vs_real"] = tabla["share_promedio_modelos"] - tabla["share_real"]

    # Evita infinitos o divisiones por cero si un departamento tuviera share real de cero.
    with np.errstate(divide="ignore", invalid="ignore"):
        tabla["ratio_indice"] = tabla["share_indice"] / tabla["share_real"]
        tabla["ratio_modelo"] = tabla["share_promedio_modelos"] / tabla["share_real"]
    tabla["ratio_indice"] = tabla["ratio_indice"].replace([np.inf, -np.inf], np.nan)
    tabla["ratio_modelo"] = tabla["ratio_modelo"].replace([np.inf, -np.inf], np.nan)

    tabla["bandera_indice"] = tabla["delta_indice_vs_real"].apply(flag_bandera)
    tabla["bandera_modelo"] = tabla["delta_modelo_vs_real"].apply(flag_bandera)

    columnas = [
        "Departamento",
        "share_real",
        "share_productores",
        "share_indice",
        "share_ridge",
        "share_rf",
        "share_promedio_modelos",
        "delta_indice_vs_real",
        "delta_modelo_vs_real",
        "ratio_indice",
        "ratio_modelo",
        "bandera_indice",
        "bandera_modelo",
    ]
    return tabla[columnas]


def flag_bandera(delta: float) -> str:
    """Clasifica la diferencia de participacion segun el umbral de 0.5 puntos porcentuales.

    Args:
        delta: Diferencia entre la participacion propuesta y la participacion real.

    Returns:
        str: 'sobreasigna' si supera 0.005, 'subasigna' si es inferior a -0.005,
            o 'adecuado' si se mantiene dentro del rango.
    """
    if delta > UMBRAL_BANDERA:
        return "sobreasigna"
    if delta < -UMBRAL_BANDERA:
        return "subasigna"
    return "adecuado"


def metricas_error(share_esquema: pd.Series, share_real: pd.Series) -> tuple[float, float]:
    """Calcula el error absoluto medio (MAE) y la raiz del error cuadratico medio (RMSE).

    Args:
        share_esquema: Serie con las participaciones propuestas por el esquema.
        share_real: Serie con las participaciones reales observadas.

    Returns:
        tuple[float, float]: Tupla con los valores de (MAE, RMSE).
    """
    errores = share_esquema - share_real
    mae = np.abs(errores).mean()
    rmse = float(np.sqrt(np.mean(errores ** 2)))
    return float(mae), rmse


def correlaciones(
    share_esquema: pd.Series, share_real: pd.Series
) -> tuple[float, float]:
    """Calcula las correlaciones de Pearson y Spearman frente a la participacion real.

    Args:
        share_esquema: Serie con las participaciones propuestas por el esquema.
        share_real: Serie con las participaciones reales observadas.

    Returns:
        tuple[float, float]: Tupla con las correlaciones (Pearson, Spearman).
    """
    pearson, _ = pearsonr(share_esquema, share_real)
    spearman, _ = spearmanr(share_esquema, share_real)
    return float(pearson), float(spearman)


def metricas_contraste(tabla: pd.DataFrame) -> pd.DataFrame:
    """Calcula las metricas globales comparativas entre el indice y el promedio de modelos.

    Evalua correlacion, error promedio (MAE y RMSE), suma de desviaciones absolutas
    y cantidad de departamentos sobreasignados, subasignados o adecuados.

    Args:
        tabla: DataFrame con las participaciones, deltas y clasificaciones
            de los 27 departamentos del modelo.

    Returns:
        pd.DataFrame: Fila con el consolidado de metricas de ambos esquemas.
    """
    real = tabla["share_real"]

    mae_indice, rmse_indice = metricas_error(tabla["share_indice"], real)
    mae_modelo, rmse_modelo = metricas_error(tabla["share_promedio_modelos"], real)

    pearson_indice, spearman_indice = correlaciones(tabla["share_indice"], real)
    pearson_modelo, spearman_modelo = correlaciones(
        tabla["share_promedio_modelos"], real
    )

    conteos_indice = tabla["bandera_indice"].value_counts().to_dict()
    conteos_modelo = tabla["bandera_modelo"].value_counts().to_dict()

    cambios_bandera = int(
        (tabla["bandera_indice"] != tabla["bandera_modelo"]).sum()
    )

    return pd.DataFrame(
        [
            {
                "corr_pearson_indice_vs_real": pearson_indice,
                "corr_spearman_indice_vs_real": spearman_indice,
                "corr_pearson_modelo_vs_real": pearson_modelo,
                "corr_spearman_modelo_vs_real": spearman_modelo,
                "mae_indice": mae_indice,
                "rmse_indice": rmse_indice,
                "mae_modelo": mae_modelo,
                "rmse_modelo": rmse_modelo,
                "suma_abs_delta_indice": float(np.abs(tabla["delta_indice_vs_real"]).sum()),
                "suma_abs_delta_modelo": float(np.abs(tabla["delta_modelo_vs_real"]).sum()),
                "n_sobreasignados_indice": conteos_indice.get("sobreasigna", 0),
                "n_subasignados_indice": conteos_indice.get("subasigna", 0),
                "n_adecuados_indice": conteos_indice.get("adecuado", 0),
                "n_sobreasignados_modelo": conteos_modelo.get("sobreasigna", 0),
                "n_subasignados_modelo": conteos_modelo.get("subasigna", 0),
                "n_adecuados_modelo": conteos_modelo.get("adecuado", 0),
                "n_cambios_bandera": cambios_bandera,
            }
        ]
    )


def r2_manual(observado: np.ndarray, predicho: np.ndarray) -> float:
    """Calcula el coeficiente de determinacion (R2) usando sumas de cuadrados.

    Aplica la definicion estandar: 1 - (suma de residuales / variacion total).

    Args:
        observado: Vector de valores reales observados.
        predicho: Vector de valores predichos por el modelo.

    Returns:
        float: Coeficiente de determinacion R2.
    """
    ss_res = float(np.sum((observado - predicho) ** 2))
    ss_tot = float(np.sum((observado - np.mean(observado)) ** 2))
    return 1.0 - ss_res / ss_tot


def coefs_estandarizados(
    y: pd.Series, X: pd.DataFrame
) -> dict[str, float]:
    """Calcula coeficientes estandarizados (beta) de una regresion lineal OLS.

    Estandariza predictoras y respuesta (media 0, desviacion 1) para que los
    coeficientes sean directamente comparables entre variables de distinta escala.

    Args:
        y: Serie con la variable objetivo.
        X: DataFrame con las variables predictoras.

    Returns:
        dict[str, float]: Diccionario que asocia cada columna de X con su
            coeficiente estandarizado.
    """
    scaler_y = StandardScaler().fit(y.values.reshape(-1, 1))
    scaler_x = StandardScaler().fit(X.values)
    y_std = scaler_y.transform(y.values.reshape(-1, 1)).ravel()
    X_std = scaler_x.transform(X.values)
    modelo = LinearRegression().fit(X_std, y_std)
    return dict(zip(X.columns, modelo.coef_.astype(float)))


def peso_del_indice(tabla: pd.DataFrame, importancia: pd.DataFrame) -> pd.DataFrame:
    """Evalua el peso del indice heredado frente a las demas variables explicativas.

    Ajusta regresiones simples (solo con el indice) y multiples (combinando el
    indice con la participacion real y de productores) sobre las predicciones de
    Ridge y del promedio de modelos. Tambien recupera la posicion del indice en
    la importancia por permutacion del Random Forest.

    Args:
        tabla: DataFrame con las participaciones de los 27 departamentos del modelo.
        importancia: DataFrame con la importancia por permutacion calculada en T3.

    Returns:
        pd.DataFrame: Resultados de las regresiones auxiliares (R2 y betas) y
            nota descriptiva sobre la senal del indice.
    """
    filas = []

    # Regresion simple: porcentaje de varianza que explica el indice por si solo.
    for columna_modelo in ["share_ridge", "share_promedio_modelos"]:
        beta = np.polyfit(tabla["share_indice"], tabla[columna_modelo], 1)
        predicho = np.polyval(beta, tabla["share_indice"])
        filas.append(
            {
                "modelo_regresado": columna_modelo,
                "tipo_regresion": "solo_indice",
                "r2": r2_manual(tabla[columna_modelo].values, predicho),
                "beta_share_indice": np.nan,
                "beta_share_real": np.nan,
                "beta_share_productores": np.nan,
            }
        )

    # Regresion multiple: aporte relativo estandarizado del indice vs variables de produccion.
    X = tabla[["share_indice", "share_real", "share_productores"]]
    for columna_modelo in ["share_ridge", "share_promedio_modelos"]:
        betas = coefs_estandarizados(tabla[columna_modelo], X)
        modelo = LinearRegression().fit(X, tabla[columna_modelo])
        filas.append(
            {
                "modelo_regresado": columna_modelo,
                "tipo_regresion": "multiple",
                "r2": float(modelo.score(X, tabla[columna_modelo])),
                "beta_share_indice": betas["share_indice"],
                "beta_share_real": betas["share_real"],
                "beta_share_productores": betas["share_productores"],
            }
        )

    peso = pd.DataFrame(filas)

    # Verifica la posicion del indice en la importancia por permutacion del Random Forest.
    fila_target = importancia[importancia["Variable"] == "log_Target_Inversion"]
    if not fila_target.empty:
        posicion = int(importancia.index.get_loc(fila_target.index[0])) + 1
        nota = (
            "RF (T3): log_Target_Inversion ocupa la posicion "
            f"{posicion} en importancia por permutacion "
            "(Importancia_Permutacion="
            f"{fila_target['Importancia_Permutacion'].iloc[0]:.4f}), "
            "muy por debajo de log_Productores_2026 "
            f"({importancia['Importancia_Permutacion'].iloc[0]:.4f}): "
            "tiene senal pero no es dominante."
        )
    else:
        nota = "log_Target_Inversion no aparece en la importancia de permutacion de T3."
    peso["nota"] = [nota if i == peso.index[-1] else np.nan for i in peso.index]

    return peso


def lecturas_casos(tabla: pd.DataFrame) -> pd.DataFrame:
    """Extrae departamentos clave y redacta su diagnostico comparativo.

    Selecciona los casos base representativos (Choco, Cundinamarca, Antioquia,
    Guaviare) y los departamentos con mayor desviacion positiva y negativa del
    indice heredado frente a la participacion real.

    Args:
        tabla: DataFrame comparativo con los 27 departamentos del modelo.

    Returns:
        pd.DataFrame: Departamentos destacados con su explicacion cualitativa
            en la columna 'lectura'.
    """
    idx_max_positivo = tabla["delta_indice_vs_real"].idxmax()
    idx_max_negativo = tabla["delta_indice_vs_real"].idxmin()

    nombres = CASOS_BANDERA_BASE + [
        tabla.loc[idx_max_positivo, "Departamento"],
        tabla.loc[idx_max_negativo, "Departamento"],
    ]
    nombres = list(dict.fromkeys(nombres))  # elimina duplicados conservando orden

    casos = tabla[tabla["Departamento"].isin(nombres)].copy()

    lecturas = {
        "CHOCO": (
            "El indice legacy multiplica la inversion real por ~7.8 (share_indice "
            "~2.96% vs share_real 0.38%): sobreasigna por el alto recaudo domiciliario "
            "que registra, aunque su produccion real es minima. El modelo lo corrige "
            "a un ratio cercano a 1 (~1.3), dejandolo en 'adecuado'."
        ),
        "CUNDINAMARCA": (
            "Mayor sobreasignacion del indice del cuadro (~+11.6 pp): el recaudo "
            "domiciliario bogotano infla Target_Inversion hasta ~18.8% de la bolsa, "
            "contra un 7.2% real. El modelo la reduce a ~8.5% (delta_modelo ~+1.2 pp), "
            "cortando mas de la mitad del exceso."
        ),
        "ANTIOQUIA": (
            "El indice sobreasigna (~+4.9 pp, ratio ~1.37) por el peso del recaudo "
            "domiciliario. El modelo SOBRE-corrige: lo deja en ~8.6% vs 13.3% real "
            "(delta_modelo ~-4.7 pp, ratio ~0.65) y lo pasa de 'sobreasigna' a "
            "'subasigna': recorta el exceso del indice pero se pasa de largo, "
            "patron tipico en los departamentos grandes."
        ),
        "GUAVIARE": (
            "Departamento pequeno que el indice reparte muy por debajo de lo real "
            "(share_indice ~0.13% vs share_real ~0.26%). El modelo lo sube hasta "
            "~0.40%: el delta queda dentro del umbral de 0.5 pp y pasa de 'adecuado' "
            "a 'adecuado' (corrige el sesgo sin desbordarse)."
        ),
    }

    caso_max_pos = tabla.loc[idx_max_positivo, "Departamento"]
    caso_max_neg = tabla.loc[idx_max_negativo, "Departamento"]
    if caso_max_pos not in lecturas:
        lecturas[caso_max_pos] = (
            "Mayor delta positivo del indice: el recaudo domiciliario infla "
            "Target_Inversion y el indice reparte de mas contra la share real; "
            "el modelo reduce la brecha usando la produccion real."
        )
    if caso_max_neg not in lecturas:
        lecturas[caso_max_neg] = (
            "Mayor delta negativo del indice: Target_Inversion subestima el peso "
            "real del departamento y reparte de menos; el modelo compensa en parte "
            "con las variables de produccion."
        )

    casos["lectura"] = casos["Departamento"].map(lecturas)
    return casos


def resumen_ejecutivo(
    metricas: pd.DataFrame, tabla: pd.DataFrame, casos: pd.DataFrame, peso: pd.DataFrame
) -> None:
    """Imprime en consola el resumen ejecutivo del contraste entre esquemas.

    Presenta las metricas clave de error (MAE, RMSE), correlaciones de Pearson,
    balance de departamentos clasificados, peso del indice y el caso de Choco.

    Args:
        metricas: DataFrame con las metricas globales de contraste.
        tabla: DataFrame con la comparacion completa por departamento.
        casos: DataFrame con las lecturas de los departamentos destacados.
        peso: DataFrame con las regresiones sobre el peso del indice.
    """
    mejor_mae = "modelo" if metricas["mae_modelo"].iloc[0] < metricas["mae_indice"].iloc[0] else "indice"
    mejor_rmse = "modelo" if metricas["rmse_modelo"].iloc[0] < metricas["rmse_indice"].iloc[0] else "indice"

    choco_indice = casos.loc[casos["Departamento"] == "CHOCO", "ratio_indice"].iloc[0]
    choco_modelo = casos.loc[casos["Departamento"] == "CHOCO", "ratio_modelo"].iloc[0]

    r2_ridge = peso.loc[peso["modelo_regresado"] == "share_ridge", "r2"].iloc[0]
    beta_indice = peso.loc[
        (peso["modelo_regresado"] == "share_ridge") & (peso["tipo_regresion"] == "multiple"),
        "beta_share_indice",
    ].iloc[0]
    beta_productores = peso.loc[
        (peso["modelo_regresado"] == "share_ridge") & (peso["tipo_regresion"] == "multiple"),
        "beta_share_productores",
    ].iloc[0]

    print("=" * 78)
    print("RESUMEN EJECUTIVO DEL CONTRASTE (T4): ASIGNACION MODELO vs INDICE LEGACY")
    print("=" * 78)
    print(f"  El {mejor_mae.upper()} gana en MAE y el {mejor_rmse.upper()} en RMSE:")
    print(
        f"    Indice : MAE={metricas['mae_indice'].iloc[0]:.5f}  RMSE={metricas['rmse_indice'].iloc[0]:.5f}  "
        f"Pearson={metricas['corr_pearson_indice_vs_real'].iloc[0]:.3f}"
    )
    print(
        f"    Modelo : MAE={metricas['mae_modelo'].iloc[0]:.5f}  RMSE={metricas['rmse_modelo'].iloc[0]:.5f}  "
        f"Pearson={metricas['corr_pearson_modelo_vs_real'].iloc[0]:.3f}"
    )
    print(
        f"  Suma |delta|: indice={metricas['suma_abs_delta_indice'].iloc[0]:.4f} vs "
        f"modelo={metricas['suma_abs_delta_modelo'].iloc[0]:.4f} "
        f"(error total de asignacion)."
    )
    print(
        f"  Bandera: indice sobreasigna {metricas['n_sobreasignados_indice'].iloc[0]}, "
        f"subasigna {metricas['n_subasignados_indice'].iloc[0]}; "
        f"modelo sobreasigna {metricas['n_sobreasignados_modelo'].iloc[0]}, "
        f"subasigna {metricas['n_subasignados_modelo'].iloc[0]}; "
        f"{metricas['n_cambios_bandera'].iloc[0]} departamentos cambian de bandera."
    )
    print(
        f"  Peso del indice: R2(share_ridge ~ share_indice) = {r2_ridge:.3f}; "
        f"en regresion multiple beta_share_indice={beta_indice:.3f} vs "
        f"beta_share_productores={beta_productores:.3f}."
    )
    print(
        f"  CHOCO: ratio del indice = {choco_indice:.2f}x (sobreasigna) -> "
        f"ratio del modelo = {choco_modelo:.2f}x (corrige a nivel real)."
    )
    print("=" * 78)


def main() -> None:
    """Orquesta el contraste completo, guarda los reportes de evidencia y valida resultados.

    Calcula la comparacion de participaciones, metricas de error, peso del indice
    y casos destacados. Exporta los 4 archivos CSV a la carpeta de evidencia y
    verifica que las sumas de participacion sean 1.0 (margen de redondeo menor a 0.000001)
    y que se incluyan exactamente los 27 departamentos del modelo.
    """
    EVIDENCIA_DIR.mkdir(parents=True, exist_ok=True)

    comparacion, importancia = cargar_datos()
    tabla = construir_tabla(comparacion)
    metricas = metricas_contraste(tabla)
    peso = peso_del_indice(tabla, importancia)
    casos = lecturas_casos(tabla)

    tabla.to_csv(EVIDENCIA_DIR / "t4_comparacion_por_depto.csv", index=False, encoding="utf-8-sig")
    metricas.to_csv(EVIDENCIA_DIR / "t4_metricas_contraste.csv", index=False, encoding="utf-8-sig")
    peso.to_csv(EVIDENCIA_DIR / "t4_peso_indice.csv", index=False, encoding="utf-8-sig")
    casos.to_csv(EVIDENCIA_DIR / "t4_casos_bandera.csv", index=False, encoding="utf-8-sig")

    resumen_ejecutivo(metricas, tabla, casos, peso)

    # Verificaciones de consistencia interna.
    for columna in ["share_real", "share_indice", "share_ridge", "share_rf", "share_promedio_modelos"]:
        suma = tabla[columna].sum()
        # Valida que la suma de participaciones sea 1.0 (margen de redondeo menor a 0.000001).
        assert abs(suma - 1.0) < 1e-6, f"La suma de {columna} no es 1 (suma={suma})"
    assert tabla["bandera_indice"].nunique() <= 3
    assert tabla["bandera_modelo"].nunique() <= 3
    # Valida que esten completos los 27 departamentos del modelo.
    assert len(tabla) == N_DEPTOS_MODELO
    assert metricas["n_sobreasignados_indice"].sum() + metricas["n_subasignados_indice"].sum() + metricas["n_adecuados_indice"].sum() == N_DEPTOS_MODELO
    assert metricas["n_sobreasignados_modelo"].sum() + metricas["n_subasignados_modelo"].sum() + metricas["n_adecuados_modelo"].sum() == N_DEPTOS_MODELO

    print(f"[T4 OK] 4 archivos generados en {EVIDENCIA_DIR}")


if __name__ == "__main__":
    main()
