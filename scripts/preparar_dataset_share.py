"""Preparacion del dataset con target de share historico y tratamiento de valores atipicos (Tarea T1).

Construye la base de datos de entrenamiento para el modelo de reinversion sobre los 27
departamentos del modelo. Reemplaza el indice Target_Inversion heredado por un target de
share relativo basado en el promedio historico de inversion 2017-2026. Aplica tecnicas
robustas de deteccion de valores atipicos (rango intercuartilico y z-score robusto) y
transformaciones de estabilizacion (log1p para variables de gran escala y winsorizacion)
para evitar sobreasignaciones desproporcionadas (como el caso historico de Choco en el
indice S1 heredado).

Salidas generadas:
  1. data/processed/dataset_share.csv: Base consolidada con target de share y variables tratadas.
  2. data/results/evidencia/t1_outliers_por_depto.csv: Detalle de valores atipicos por departamento.
  3. data/results/evidencia/t1_distribucion_antes_despues.csv: Estadisticos comparativos antes y despues.

Para documentacion metodologica detallada y contexto teorico, consultar docs/documentacion_tecnica_modelo_reinversion.md.
"""

import argparse
from pathlib import Path

import numpy as np
import pandas as pd

# --- Rutas del proyecto ------------------------------------------------
ROOT = Path(__file__).resolve().parents[1]
RUTA_LEGACY = ROOT / "data/results/05_asignacion_final.csv"
RUTA_SALIDA_DATASET = ROOT / "data/processed/dataset_share.csv"
RUTA_OUTLIERS = ROOT / "data/results/evidencia/t1_outliers_por_depto.csv"
RUTA_DISTRIBUCION = ROOT / "data/results/evidencia/t1_distribucion_antes_despues.csv"
RUTA_HISTORICO = ROOT / "data/Histórico_Inversión_Departamental_PNFH_2017_2026.xlsx"

# --- Parametros configurables ------------------------------------------
# Participacion que asignaba el indice S1 heredado a Choco como respaldo si no existe el archivo 05 anterior.
CHOCO_LEGACY_S1 = 0.0296

# Variables numericas para deteccion de valores atipicos (caracteristicas del modelo).
VARIABLES_ANALISIS = [
    "Produccion_EVAS",
    "Produccion_Frutas",
    "Produccion_Hortalizas",
    "Area_EVAS",
    "Area_Frutas",
    "Area_Hortalizas",
    "Volumen_SIPSA_Total",
    "SIPSA_Frutas",
    "SIPSA_Hortalizas",
    "Productores_2026",
    "Productores_Prom",
    "Productores_Tendencia",
    "Recaudo_Domicilio",
    "Recaudo_Origen_Antes",
    "Fuga_Neta",
    "Presupuesto_Legal",
    "Presupuesto_Equidad",
    "Target_Inversion",
]

# Variables de gran escala que se transforman con log1p para atenuar colas largas sin alterar el orden relativo.
LOG_VARIABLES = [
    "Produccion_EVAS",
    "Produccion_Frutas",
    "Produccion_Hortalizas",
    "Area_EVAS",
    "Area_Frutas",
    "Area_Hortalizas",
    "Volumen_SIPSA_Total",
    "SIPSA_Frutas",
    "SIPSA_Hortalizas",
    "Recaudo_Domicilio",
    "Recaudo_Origen_Antes",
    "Presupuesto_Legal",
    "Presupuesto_Equidad",
    "Target_Inversion",
    "Productores_2026",
    "Productores_Prom",
]

# Variables expresadas como proporcion acotada entre 0 y 1: recorte suave entre percentiles 5 y 95.
WINSOR_FRACCION_VARIABLES = ["Indice_Equidad"]

# Variables que admiten valores negativos: recorte basado en el rango intercuartilico (IQR).
WINSOR_IQR_VARIABLES = ["Fuga_Neta", "Productores_Tendencia"]

# Variables criticas para el informe ejecutivo en consola.
VARIABLES_GRAVES = [
    "Recaudo_Domicilio",
    "Fuga_Neta",
    "Target_Inversion",
    "Produccion_EVAS",
]

# Umbral de z-score robusto y tolerancia de redondeo numerico flotante para asegurar suma = 1.0.
UMBRAL_Z = 3.0
TOLERANCIA_SUMA = 1e-9


def z_robusto(serie):
    """Calcula el z-score robusto de una serie usando la mediana y el MAD.

    Utiliza la mediana como medida central y la desviacion absoluta mediana (MAD)
    escalada por 0.6745 para evaluar desviaciones sin sesgo por valores extremos.

    Args:
        serie (pd.Series): Valores numericos a evaluar.

    Returns:
        pd.Series: Puntajes z robustos calculados. Retorna valores NaN si la
            dispersion MAD es igual a cero.
    """
    mediana = serie.median()
    mad = (serie - mediana).abs().median()
    if mad == 0:
        return pd.Series(np.nan, index=serie.index)
    return 0.6745 * (serie - mediana) / mad


def cargar_share_historico():
    """Carga el historico de inversion 2017-2026 y calcula el share promedio por departamento.

    Lee la hoja de ejecucion historica del Fondo Nacional de Fomento Hortifruticola,
    obtiene la proporcion anual de cada departamento respecto a la bolsa total de cada
    ano y promedia los diez periodos (2017 a 2026) para los 27 departamentos del modelo.

    Returns:
        pd.DataFrame: Tabla con columnas 'Depto' y 'Share_Historico_Prom' consolidada
            por departamento.

    Raises:
        ValueError: Si no se encuentra exactamente una fila de total general en el
            archivo historico.
    """
    import unicodedata

    def clean_depto(s):
        """Normaliza el nombre de un departamento eliminando tildes y caracteres especiales."""
        if pd.isna(s):
            return ""
        t = str(s).upper().strip()
        t = unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode("ascii")
        t = t.replace("ARCHIPIELAGO DE ", "").replace("DEPARTAMENTO", "").replace("-", "").strip()
        if "BOGOTA" in t:
            t = "BOGOTA"
        elif "ANDRES" in t or "PROVIDENCIA" in t:
            t = "SAN ANDRES"
        return t

    hist = pd.read_excel(RUTA_HISTORICO, sheet_name="Historico_Inversion_PNFH")
    # Separar fila total (match tolerante: "Inversión total", "TOTAL INVERSIÓN PNFH", ...)
    es_total = hist["Año"].astype(str).str.strip().str.lower().str.contains("total")
    if es_total.sum() != 1:
        raise ValueError(f"Se esperaba 1 fila de total en el historico, se hallaron {es_total.sum()}")
    fila_total = hist[es_total].iloc[0]
    totales = {str(y): float(fila_total[str(y)]) for y in range(2017, 2027)}

    # Filtrar solo departamentos
    deptos = hist[~es_total].copy()
    deptos["Depto"] = deptos["Año"].astype(str).str.strip().apply(clean_depto)
    deptos = deptos[deptos["Depto"] != ""].copy()

    # Calcular shares anuales
    for y in range(2017, 2027):
        c = str(y)
        deptos[c] = pd.to_numeric(deptos[c], errors="coerce").fillna(0)
        deptos[f"Share_{y}"] = deptos[c] / totales[c]

    share_cols = [f"Share_{y}" for y in range(2017, 2027)]
    deptos["Share_Historico_Prom"] = deptos[share_cols].mean(axis=1)

    # Agrupar duplicados
    deptos = deptos.groupby("Depto", as_index=False)["Share_Historico_Prom"].sum()
    return deptos


def calcular_shares(datos):
    """Calcula las proporciones de inversion real 2026, productores y el target historico.

    Obtiene la distribucion porcentual de la inversion real 2026 y de productores, y
    combina el dataset con el promedio historico 2017-2026 normalizado para que la
    bolsa total sume exactamente 1.0 (100%).

    Args:
        datos (pd.DataFrame): Datos base con variables departamentales e inversion real.

    Returns:
        tuple[pd.Series, pd.Series, pd.Series]: Tupla con tres series de proporciones
            (share_real, share_productores, target_share), cada una sumando 1.0.
    """
    share_real = datos["Inv_Real_2026"] / datos["Inv_Real_2026"].sum()

    # Cargar share historico promedio y unir con datos base
    import unicodedata

    def clean_depto(s):
        """Normaliza el nombre de un departamento eliminando tildes y caracteres especiales."""
        if pd.isna(s):
            return ""
        t = str(s).upper().strip()
        t = unicodedata.normalize("NFKD", t).encode("ascii", "ignore").decode("ascii")
        t = t.replace("ARCHIPIELAGO DE ", "").replace("DEPARTAMENTO", "").replace("-", "").strip()
        if "BOGOTA" in t:
            t = "BOGOTA"
        elif "ANDRES" in t or "PROVIDENCIA" in t:
            t = "SAN ANDRES"
        return t

    hist = cargar_share_historico()
    datos["Depto_Clean"] = datos["Departamento"].apply(clean_depto)
    datos = datos.merge(hist, left_on="Depto_Clean", right_on="Depto", how="left")
    datos["Share_Historico_Prom"] = datos["Share_Historico_Prom"].fillna(0)

    target_share = datos["Share_Historico_Prom"].copy()

    # Normalizacion para garantizar suma exacta a 1.0 (100% de la bolsa total).
    target_share = target_share / target_share.sum()

    # Conservar share_productores como variable de apoyo para el modelo
    productores = datos["Productores_Prom"]
    if productores.fillna(0).sum() <= 0:
        base = datos["Productores_2026"].fillna(datos["Productores_2026"].median())
        if base.sum() <= 0:
            base = pd.Series(1.0, index=datos.index)
        productores = base
    share_productores = productores / productores.sum()

    return share_real, share_productores, target_share


def contar_outliers(serie):
    """Cuenta los departamentos con valores atipicos segun criterios IQR o z-score robusto.

    Evalua si los valores caen fuera de 1.5 veces el rango intercuartilico respecto a los
    cuartiles Q1 y Q3, o si su z-score robusto supera el umbral configurado de 3.0.

    Args:
        serie (pd.Series): Serie numerica de la variable analizada.

    Returns:
        int: Cantidad de departamentos identificados con valores atipicos.
    """
    q1, q3 = serie.quantile([0.25, 0.75])
    iqr = q3 - q1
    es_iqr = (serie < q1 - 1.5 * iqr) | (serie > q3 + 1.5 * iqr)
    es_z = z_robusto(serie).abs() > UMBRAL_Z
    return int((es_iqr | es_z).sum())


def detectar_outliers(datos):
    """Identifica valores atipicos por departamento y variable con criterios estadisticos y de negocio.

    Aplica simultaneamente el criterio de rango intercuartilico (IQR), el umbral de z-score
    robusto (|z| > 3.0) y reglas estructurales del modelo (como Recaudo_Domicilio igual a cero,
    que anula el piso legal de asignacion). Asigna una fila 'NINGUNO' a los departamentos sin anomalias.

    Args:
        datos (pd.DataFrame): Conjunto de datos con las variables de los 27 departamentos del modelo.

    Returns:
        pd.DataFrame: Tabla con el detalle de departamentos, variables, valores observados,
            limites calculados, indicadores booleanos y clasificacion del tipo de valor atipico.
    """
    registros = []
    for var in VARIABLES_ANALISIS:
        serie = pd.to_numeric(datos[var], errors="coerce")
        q1, q3 = serie.quantile([0.25, 0.75])
        iqr = q3 - q1
        lim_inf = q1 - 1.5 * iqr
        lim_sup = q3 + 1.5 * iqr
        mediana = serie.median()
        z = z_robusto(serie)
        for dep, val, zv in zip(datos["Departamento"], serie, z):
            if pd.isna(val):
                continue
            es_iqr = (val < lim_inf) or (val > lim_sup)
            es_z = (not pd.isna(zv)) and abs(zv) > UMBRAL_Z
            # Caso estructural: Recaudo_Domicilio en 0 anula la base del piso legal del 50%.
            estructural = (var == "Recaudo_Domicilio") and (val == 0)
            if not (es_iqr or es_z or estructural):
                continue
            if estructural:
                tipo = "estructural-domicilio0"
            elif val >= mediana:
                tipo = "alto"
            else:
                tipo = "bajo"
            registros.append(
                {
                    "Departamento": dep,
                    "Variable": var,
                    "Valor": val,
                    "Q1": q1,
                    "Q3": q3,
                    "IQR": iqr,
                    "Limite_Inferior": lim_inf,
                    "Limite_Superior": lim_sup,
                    "es_IQR": bool(es_iqr),
                    "z_robusto": zv,
                    "es_z": bool(es_z),
                    "Tipo": tipo,
                }
            )

    tabla = pd.DataFrame(registros)
    deptos_con_outliers = set(tabla["Departamento"]) if not tabla.empty else set()
    sin_outliers = [d for d in datos["Departamento"] if d not in deptos_con_outliers]
    if sin_outliers:
        marca = pd.DataFrame(
            {"Departamento": sin_outliers, "Variable": ["NINGUNO"] * len(sin_outliers)}
        )
        tabla = pd.concat([tabla, marca], ignore_index=True)
    return tabla.sort_values(["Departamento", "Variable"]).reset_index(drop=True)


def tratar_variables(datos, target_share):
    """Aplica transformaciones de escala logaritmica y winsorizacion a las variables del modelo.

    Comprime variables de gran magnitud con log1p, aplica recorte por percentiles a indices
    acotados entre 0 y 1, y aplica winsorizacion por rango intercuartilico a variables con
    posibles valores negativos. Si el target de share contiene ceros exactos, aplica un recorte
    suave y re-normaliza la suma a 1.0.

    Args:
        datos (pd.DataFrame): Conjunto de datos con las variables originales de los departamentos.
        target_share (pd.Series): Serie con las participaciones objetivo calculadas.

    Returns:
        pd.DataFrame: Nuevas columnas transformadas con prefijos 'log_', 'winsor_' y la columna
            'target_share_winsor'.
    """
    tratadas = pd.DataFrame(index=datos.index)

    for var in LOG_VARIABLES:
        tratadas["log_" + var] = np.log1p(datos[var])

    for var in WINSOR_FRACCION_VARIABLES:
        p05, p95 = datos[var].quantile([0.05, 0.95])
        tratadas["winsor_" + var] = datos[var].clip(lower=p05, upper=p95)

    for var in WINSOR_IQR_VARIABLES:
        q1, q3 = datos[var].quantile([0.25, 0.75])
        iqr = q3 - q1
        lim_inf = q1 - 1.5 * iqr
        lim_sup = q3 + 1.5 * iqr
        tratadas["winsor_" + var] = datos[var].clip(lower=lim_inf, upper=lim_sup)

    # El target de share es una proporcion de 0 a 1: recorte suave solo ante ceros exactos y re-normalizacion a 1.0.
    share_winsor = target_share.copy()
    if (share_winsor == 0).any():
        share_winsor = share_winsor.clip(lower=0.001, upper=0.999)
    share_winsor = share_winsor / share_winsor.sum()
    tratadas["target_share_winsor"] = share_winsor

    return tratadas


def estadisticos(serie):
    """Calcula indicadores de resumen estadistico de posicion, dispersion y asimetria.

    Args:
        serie (pd.Series): Serie numerica con los datos observados.

    Returns:
        dict[str, float]: Diccionario con el valor minimo, percentiles 1, 25, 50 (mediana),
            75 y 99, valor maximo y coeficiente de asimetria (skewness).
    """
    return {
        "min": serie.min(),
        "p1": serie.quantile(0.01),
        "p25": serie.quantile(0.25),
        "mediana": serie.median(),
        "p75": serie.quantile(0.75),
        "p99": serie.quantile(0.99),
        "max": serie.max(),
        "skewness": serie.skew(),
    }


def _agregar_filas(tabla, variable, departamento, antes, despues, n_antes, n_despues):
    """Agrega a la tabla de seguimiento las metricas comparativas de una variable antes y despues del tratamiento.

    Calcula los estadisticos descriptivos para los valores antes y despues de la
    transformacion y registra la reduccion en la cantidad de valores atipicos detectados.

    Args:
        tabla (list[dict]): Lista acumuladora de registros comparativos.
        variable (str): Nombre de la variable evaluada.
        departamento (str): Nombre del departamento o etiqueta de alcance (ej. 'GLOBAL').
        antes (pd.Series): Serie con los valores originales sin transformar.
        despues (pd.Series): Serie con los valores tratados (log1p o winsorizados).
        n_antes (int): Numero de valores atipicos identificados antes del tratamiento.
        n_despues (int): Numero de valores atipicos identificados despues del tratamiento.

    Returns:
        None: Modifica la lista 'tabla' agregando los registros correspondientes.
    """
    est_antes = estadisticos(antes)
    est_despues = estadisticos(despues)
    for stat in ["min", "p1", "p25", "mediana", "p75", "p99", "max", "skewness"]:
        tabla.append(
            {
                "Variable": variable,
                "Departamento": departamento,
                "Estadistico": stat,
                "Antes": est_antes[stat],
                "Despues": est_despues[stat],
            }
        )
    tabla.append(
        {
            "Variable": variable,
            "Departamento": departamento,
            "Estadistico": "n_outliers",
            "Antes": n_antes,
            "Despues": n_despues,
        }
    )


def comparar_distribucion(datos, outliers, tratadas, target_share, share_winsor):
    """Genera la comparativa estadistica completa del efecto del tratamiento en las variables.

    Construye una tabla consolidada con las metricas antes y despues de todas las variables
    analizadas, el target de share y el caso testigo del departamento de Choco.

    Args:
        datos (pd.DataFrame): Datos originales con las variables sin transformar.
        outliers (pd.DataFrame): Registro de valores atipicos detectados por departamento y variable.
        tratadas (pd.DataFrame): Columnas transformadas resultantes de la etapa de tratamiento.
        target_share (pd.Series): Proporciones objetivo historicas sin winsorizar.
        share_winsor (pd.Series): Proporciones objetivo tratadas y re-normalizadas a suma 1.0.

    Returns:
        pd.DataFrame: Tabla estructurada con las metricas comparativas antes y despues del tratamiento.
    """
    col_tratada = {}
    for var in LOG_VARIABLES:
        col_tratada[var] = "log_" + var
    for var in WINSOR_FRACCION_VARIABLES + WINSOR_IQR_VARIABLES:
        col_tratada[var] = "winsor_" + var

    filas = []
    for var in VARIABLES_ANALISIS:
        n_antes = int(
            outliers[(outliers["Variable"] == var)].shape[0]
        )
        _agregar_filas(
            filas,
            variable=var,
            departamento="GLOBAL",
            antes=datos[var],
            despues=tratadas[col_tratada[var]],
            n_antes=n_antes,
            n_despues=contar_outliers(tratadas[col_tratada[var]]),
        )

    # target_share: comparacion antes (crudo) vs despues (winsor re-normalizado).
    _agregar_filas(
        filas,
        variable="target_share",
        departamento="GLOBAL",
        antes=target_share,
        despues=share_winsor,
        n_antes=contar_outliers(target_share),
        n_despues=contar_outliers(share_winsor),
    )

    # Valor del share de Choco (antes y despues): evaluacion del caso critico del modelo.
    choco_real = datos.loc[datos["Departamento"] == "CHOCO", "Inv_Real_2026"].iloc[0]
    choco_share = choco_real / datos["Inv_Real_2026"].sum()
    filas.append(
        {
            "Variable": "target_share",
            "Departamento": "CHOCO",
            "Estadistico": "Valor",
            "Antes": float(target_share.loc[datos["Departamento"] == "CHOCO"].iloc[0]),
            "Despues": float(share_winsor.loc[datos["Departamento"] == "CHOCO"].iloc[0]),
        }
    )
    filas.append(
        {
            "Variable": "share_real",
            "Departamento": "CHOCO",
            "Estadistico": "Valor",
            "Antes": float(choco_share),
            "Despues": float(choco_share),
        }
    )

    return pd.DataFrame(filas)


def choco_legacy_s1():
    """Obtiene la proporcion de la bolsa asignada a Choco por el indice S1 en el archivo anterior.

    Intenta leer el resultado de asignacion anterior para extraer la participacion porcentual
    de Choco calculada bajo la metodologia previa. Si el archivo no esta disponible o no contiene
    datos validos, utiliza la cuota fija de respaldo configurada.

    Returns:
        float: Proporcion relativa asignada a Choco respecto al total de la bolsa.
    """
    try:
        tabla = pd.read_csv(RUTA_LEGACY)
        fila = tabla[tabla["Departamento"] == "CHOCO"]
        if not fila.empty and fila["Target_Inversion"].iloc[0] > 0:
            return fila["Target_Inversion"].iloc[0] / tabla["Target_Inversion"].sum()
    except Exception:
        pass
    return CHOCO_LEGACY_S1


def imprimir_resumen(datos, outliers, share_winsor, legacy_s1):
    """Muestra en consola el informe de la preparacion del dataset y validaciones de consistencia.

    Presenta el total de departamentos procesados, el contraste del caso Choco frente a la
    asignacion anterior, los tres principales valores atipicos de las variables criticas y
    la verificacion matematica de que las participaciones sumen exactamente 1.0.

    Args:
        datos (pd.DataFrame): Base de datos consolidada con las participaciones departamentales.
        outliers (pd.DataFrame): Detalle de valores atipicos identificados en el analisis.
        share_winsor (pd.Series): Serie con el target de share tratado y re-normalizado.
        legacy_s1 (float): Participacion asignada a Choco por el indice S1 heredado.

    Returns:
        None: Emite la salida formateada directamente a la consola.
    """
    n = len(datos)
    choco_idx = datos.index[datos["Departamento"] == "CHOCO"][0]
    choco = datos.loc[choco_idx]
    target_sum = datos["target_share"].sum()
    winsor_sum = share_winsor.sum()

    print("=== T1 · Preparacion del dataset con target de share ===")
    print(f"Departamentos: {n}")
    print("Target: share historico promedio 2017-2026 (ya no usa proxy productores)")
    print()
    print("=== Caso CHOCO ===")
    print(
        f"  indice S1 legacy (05 viejo) : {legacy_s1:.2%} de la bolsa"
    )
    print(f"  share_real (Inv_Real_2026) : {choco['share_real']:.2%}")
    print(f"  target_share (hist promedio): {choco['target_share']:.2%}")
    print(f"  target_share_winsor        : {share_winsor[choco_idx]:.2%}")
    print()
    print("=== Top 3 outliers por variable grave ===")
    for var in VARIABLES_GRAVES:
        bloque = outliers[outliers["Variable"] == var].copy()
        bloque = bloque.loc[bloque["z_robusto"].notna()]
        top = bloque.reindex(bloque["z_robusto"].abs().sort_values(ascending=False).index).head(3)
        print(f"  {var}:")
        if top.empty:
            print("    (sin outliers detectados)")
        else:
            for _, fila in top.iterrows():
                es = "IQR/z" if fila["es_IQR"] and fila["es_z"] else ("IQR" if fila["es_IQR"] else "z")
                print(
                    f"    {fila['Departamento']:<22s} valor={fila['Valor']:>18.4g} "
                    f"z={fila['z_robusto']:>8.2f} ({es}) tipo={fila['Tipo']}"
                )
    print()
    print("=== Verificacion de suma de shares ===")
    print(f"  share_real          : {datos['share_real'].sum():.12f} (debe ser 1)")
    print(f"  share_productores   : {datos['share_productores'].sum():.12f} (debe ser 1)")
    print(f"  target_share        : {target_sum:.12f} (debe ser 1)")
    print(f"  target_share_winsor : {winsor_sum:.12f} (debe ser 1)")
    print()
    ok = (
        abs(target_sum - 1.0) < TOLERANCIA_SUMA
        and abs(winsor_sum - 1.0) < TOLERANCIA_SUMA
    )
    print(f"Resultado de la verificacion suma=1: {'OK' if ok else 'FALLO'}")


def main():
    """Ejecuta el flujo completo de preparacion del dataset de share y reporte de valores atipicos.

    Lee el archivo de caracteristicas base, calcula las participaciones de referencia y el
    target historico promedio 2017-2026 sobre los 27 departamentos del modelo, valida que las
    sumas cierren exactamente en 1.0 (con una tolerancia de redondeo flotante de 1e-9), detecta
    valores atipicos, aplica las transformaciones de escala y winsorizacion, guarda los archivos
    procesados y de evidencia, y presenta el resumen final en pantalla.

    Returns:
        None
    """
    parser = argparse.ArgumentParser(
        description="Prepara dataset_share.csv desde ml_dataset_features"
    )
    parser.add_argument(
        "--dataset",
        type=str,
        default="data/processed/ml_dataset_features.csv",
        help="Ruta al dataset base (ml_dataset_features*.csv)",
    )
    args = parser.parse_args()

    ruta_entrada = Path(args.dataset)
    if not ruta_entrada.is_absolute():
        ruta_entrada = ROOT / ruta_entrada
    print(f"[T1] Leyendo dataset base: {ruta_entrada}")
    datos = pd.read_csv(ruta_entrada)
    col_originales = [c for c in datos.columns if c != "Departamento"]

    share_real, share_productores, target_share = calcular_shares(datos)
    datos = datos.copy()
    datos["share_real"] = share_real
    datos["share_productores"] = share_productores
    datos["target_share"] = target_share

    # Verificacion de consistencia: la suma de participaciones debe ser exactamente 1.0 (tolerancia 1e-9).
    assert abs(target_share.sum() - 1.0) < TOLERANCIA_SUMA, "target_share no suma 1"
    assert abs(share_real.sum() - 1.0) < TOLERANCIA_SUMA, "share_real no suma 1"
    assert abs(share_productores.sum() - 1.0) < TOLERANCIA_SUMA, "share_productores no suma 1"

    outliers = detectar_outliers(datos)
    tratadas = tratar_variables(datos, target_share)
    share_winsor = tratadas["target_share_winsor"]

    distribucion = comparar_distribucion(datos, outliers, tratadas, target_share, share_winsor)

    # Orden de salida consolidado: departamento, targets de share, variables originales y tratadas.
    salida = pd.concat(
        [
            datos[["Departamento", "target_share", "share_real", "share_productores"]],
            datos[col_originales],
            tratadas,
        ],
        axis=1,
    )

    for ruta in [RUTA_OUTLIERS, RUTA_DISTRIBUCION]:
        ruta.parent.mkdir(parents=True, exist_ok=True)

    salida.to_csv(RUTA_SALIDA_DATASET, index=False)
    outliers.to_csv(RUTA_OUTLIERS, index=False)
    distribucion.to_csv(RUTA_DISTRIBUCION, index=False)

    legacy_s1 = choco_legacy_s1()
    imprimir_resumen(datos, outliers, share_winsor, legacy_s1)


if __name__ == "__main__":
    main()
