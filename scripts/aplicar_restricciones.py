"""
Motor de la cascada de distribucion 2027 (TAREA T5 de implementacion).

Reemplaza la logica anterior de piso/CAP sobre la bolsa legacy (~$65.7B) por
la cascada oficial de distribucion 2027, trabajando DIRECTAMENTE a escala
BOLSA_2027 ($45.235.957.632) — sin re-escalado posterior entre bolsas.

Etapas de la cascada (en orden):

  Etapa 0  Bogota D.C. se fusiona en CUNDINAMARCA. YA EXISTE en el dataset
           del modelo: src/wrangling.py:465-487
           (_consolidate_bogota_into_cundinamarca, llamada en la linea 221).
           No se reimplementa aqui; el cargador de recaudo 2027
           (src/parametros_2027.py) aplica la misma fusion (y la de
           Uraba -> Antioquia) sobre la hoja Proyeccion_Recaudo para que el
           piso legal se calcule sobre el mismo universo consolidado.
  Etapa 1  Fitosanitario FIJO por departamento (hoja Fitosanitario_2027 de
           data/Data_Parametros_2027.xlsx, via src/parametros_2027.py).
  Etapa 2  Proyectos productivos FIJOS por departamento (hoja
           Proyectos_2027, modalidad unica COMPLETOS, con repartos
           multi-departamentales explicitos).
  Etapa 3  PNFH sobre el remanente: BOLSA_2027 - Fito - Proyectos - Otros
           (= $33.744.433.153, PNFH_REMANENTE_2027 en src/config.py; el
           excedente de la hoja Control NO son alianzas, va a engrosar esta
           bolsa PNFH — ver Etapa 4).
             3a) PISO LEGAL DURO (Ley 118/1994, Art. 8): cada departamento
                 debe recibir >= 50% de su recaudo 2027 contando el TOTAL
                 recibido (fito + proyectos + PNFH + otros). Los faltantes
                 se cubren PRIMERO desde la bolsa PNFH. El piso es
                 INVIOLABLE. El CAP del 15% fue ELIMINADO de la cascada
                 (decision 2026-09-19: el piso legal prima); el parametro
                 CAP_FRACCION de src/config.py queda reservado (None = sin
                 CAP) para una eventual reactivacion futura.
                3b) El remanente 3b se distribuye por el share del indice de
                    equidad del escenario (share_promedio_modelos de T4) y
                    luego se aplican los top-ups de FOMENTO ESPECIAL. La
                    maquinaria de fomento esta presente y funcional, pero hoy
                    no hay objetivos activos (objetivo fijo de SUCRE
                    eliminado 2026-09-21 por decision del usuario, en
                    evaluacion; regla CHOCO eliminada el mismo dia). Los
                    top-ups se financian del propio remanente 3b reduciendo
                    pro-rata la equidad de los demas departamentos; si el
                    remanente no alcanza, se financian pro-rata y se reporta
                    el faltante. Nunca se rompe el piso ni el total de la
                    bolsa.
  Etapa 4  Otros/alianzas: DEPRECADA — la hoja Alianzas_2026 fue eliminada
           y su contenido ahora se administra bajo Proyectos_2027, por lo
           que la bolsa Otros queda en $0 para todos los departamentos. Se
           conserva la columna por compatibilidad con el formato de salida.
           Se calcula antes de la Etapa 3 porque el piso legal cuenta el
           total recibido, pero conceptualmente es la ultima bolsa de la
           cascada.

Notas de diseno:
  - Universo: los 27 departamentos del dataset del modelo (dataset_share).
    SAN ANDRES tiene recaudo 2027 en la hoja pero esta excluido del modelo
    (EXCLUDED_ISLAS en src/config.py), por lo que la cascada no le asigna
    y su piso (~$53,6M) queda fuera del alcance de este modelo.
  - Con la correccion GS (variante C, hoja Proyeccion_Recaudo_GS_C desde
    2026-10-14) GUAVIARE y CHOCO ya tienen recaudo 2027: $8.709.518 y
    $446.514 respectivamente (con la hoja anterior, Proyeccion_Recaudo_GS_B
    de la variante B, eran $0 y $30.246). Sus pisos legales son $4.354.759
    y $223.257, ambos auto-cubiertos por sus rubros fijos (PNFH_Piso $0).
  - Toca_CAP se conserva como columna siempre False (deprecada, sin CAP).
  - Los montos se guardan con precision completa; las verificaciones usan
    tolerancia de +-1 peso.

Fuentes:
  - data/processed/dataset_share.csv                    universo + share_real (T1)
  - data/results/evidencia/t4_comparacion_por_depto.csv share_promedio_modelos (T4)
  - data/Data_Parametros_2027.xlsx                      parametros oficiales 2027

Salidas (carpeta data/results/evidencia/):
  - t5_asignacion_final_modelo.csv   tabla por departamento con trazabilidad
                                     completa por etapa de la cascada
  - t5_metricas_restricciones.csv    metricas agregadas de la cascada
  - t5_casos_clave.csv               casos destacados con lectura de que paso

Identificadores en ingles; docstrings y comentarios en espanol neutro.
"""

import sys
from pathlib import Path

import numpy as np
import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import sys as _sys
from pathlib import Path as _Path
_sys.path.insert(0, str(_Path(__file__).resolve().parents[1]))
from src.config import N_DEPTOS_MODELO, EXCLUDED_SIN_RECAUDO  # noqa: E402
from src.config import (
    BOLSA_2027,
    BOLSA_OTROS_ALIANZAS,
    CHOCO_ALIANZAS_FIJO,
    PISO_FRACCION,
    CAP_FRACCION,
    PNFH_REMANENTE_2027,
    RECAUDO_2027_TOTAL,
)
from src.parametros_2027 import (
    cargar_recaudo_2027,
    cargar_fitosanitario_2027,
    cargar_proyectos_2027,
    cargar_alianzas_2026,
)

BASE_DIR = Path(__file__).resolve().parent.parent
PROCESSED_DIR = BASE_DIR / "data" / "processed"
EVIDENCIA_DIR = BASE_DIR / "data" / "results" / "evidencia"

TOL_MONTO = 1.0  # Margen de máximo $1 peso por diferencias de redondeo

CASOS_CLAVE = ["CHOCO", "SUCRE", "ANTIOQUIA", "CUNDINAMARCA", "META"]

# Objetivos de fomento especial PNFH (etapa 3b): sin objetivos activos
# (SUCRE eliminado 2026-09-21 por decision del usuario, en evaluacion;
# CHOCO eliminado el mismo dia). La maquinaria de top-ups de abajo se
# conserva intacta y funcional para una futura reactivacion: agregar una
# entrada aqui la reactiva.
OBJETIVOS_FOMENTO = {}


def cargar_datos() -> pd.DataFrame:
    r"""Carga los datos base de los 27 departamentos del modelo.

    Lee los archivos de entrada correspondientes a T1 (recaudo histórico domiciliario
    y share real) y T4 (índice de equidad promedio de los modelos), uniéndolos por
    departamento.

    Returns:
        pd.DataFrame: Tabla con los 27 departamentos y las columnas 'Departamento',
            'Recaudo_Domicilio', 'share_real' y 'share_promedio_modelos'.

    Raises:
        ValueError: Si la tabla no contiene exactamente los 27 departamentos
            o si existen valores nulos en la información combinada.
    """
    dataset = pd.read_csv(PROCESSED_DIR / "dataset_share.csv", encoding="utf-8-sig")
    dataset = dataset[["Departamento", "Recaudo_Domicilio", "share_real"]]

    t4 = pd.read_csv(
        EVIDENCIA_DIR / "t4_comparacion_por_depto.csv", encoding="utf-8-sig"
    )
    t4 = t4[["Departamento", "share_promedio_modelos"]]

    tabla = dataset.merge(t4, on="Departamento")
    if len(tabla) != N_DEPTOS_MODELO:
        raise ValueError(f"Se esperaban {N_DEPTOS_MODELO} departamentos, se encontraron {len(tabla)}")
    if tabla.isnull().any().any():
        raise ValueError("Hay valores nulos en la union de datos de T1/T4")
    return tabla


def _merge_parametro(df: pd.DataFrame, param: pd.DataFrame, columna: str) -> pd.DataFrame:
    r"""Une un parámetro 2027 a la tabla de los 27 departamentos del modelo.

    Realiza un cruce por la izquierda (left merge) sobre la columna 'Departamento'
    y completa con 0.0 los valores faltantes.

    Args:
        df (pd.DataFrame): Tabla principal con los departamentos del modelo.
        param (pd.DataFrame): Tabla con el parámetro a incorporar.
        columna (str): Nombre de la columna del parámetro numérico a integrar.

    Returns:
        pd.DataFrame: Tabla actualizada con la nueva columna numérica.
    """
    df = df.merge(param, on="Departamento", how="left")
    df[columna] = df[columna].fillna(0.0)
    return df


def ejecutar_cascada(tabla: pd.DataFrame) -> tuple[pd.DataFrame, dict]:
    r"""Ejecuta la cascada presupuestal 2027 sobre los 27 departamentos del modelo.

    Aplica en orden estricto las etapas de asignación:
      1. Cruce de parámetros oficiales 2027 (recaudo, fitosanitario y proyectos
         fijos, en modalidad única 'completos').
      2. Registro del rubro Otros/Alianzas (actualmente $0 al estar integrado en proyectos).
      3. Cálculo del piso legal duro del 50% (Ley 118 de 1994, Art. 8) y cobertura de
         faltantes con cargo prioritario a la bolsa PNFH.
      4. Distribución del remanente de la bolsa PNFH según el índice de equidad (T4).
      5. Aplicación opcional de apoyos de fomento especial (financiados entre los
         demás departamentos sin comprometer sus pisos legales).

    Args:
        tabla (pd.DataFrame): Tabla base con los 27 departamentos y sus cuotas de equidad.

    Returns:
        tuple[pd.DataFrame, dict]: Tupla con:
            - pd.DataFrame: Tabla detallada con los montos asignados a cada departamento
              en cada etapa de la cascada y banderas de cumplimiento de piso.
            - dict: Métricas consolidadas de control presupuestal y balance de bolsas.

    Raises:
        NotImplementedError: Si CAP_FRACCION está configurado (el tope superior del 15%
            fue retirado para garantizar el cumplimiento incondicional del piso legal).
        ValueError: Si la suma de faltantes del piso legal supera el valor total de
            la bolsa PNFH disponible.
    """
    if CAP_FRACCION is not None:
        raise NotImplementedError(
            "CAP_FRACCION esta configurado pero la cascada 2027 no implementa "
            "CAP (eliminado por decision 2026-09-19: el piso legal es "
            "inviolable). Reactivarlo requiere una decision de diseno explicita."
        )

    df = tabla.copy()

    # ── Parámetros oficiales 2027 (src/parametros_2027.py) ──────────────────
    df = _merge_parametro(df, cargar_recaudo_2027(), "Recaudo_2027")
    df = _merge_parametro(df, cargar_fitosanitario_2027(), "Fito_Asignado")
    df = _merge_parametro(df, cargar_proyectos_2027(), "Proyectos_Asignado")
    alianzas = cargar_alianzas_2026()

    # ── Etapa 4 (Alianzas absorbidas por Proyectos_2027) ───────────────────
    # La bolsa Otros queda en $0 porque fue integrada a proyectos productivos.
    # Se conserva la columna por compatibilidad con el formato de salida.
    df["Otros_Alianzas"] = 0.0

    # ── Etapas 1, 2 y 4: rubros fijos ya asignados ──────────────────────────
    df["Recibido_Fijo"] = (
        df["Fito_Asignado"] + df["Proyectos_Asignado"] + df["Otros_Alianzas"]
    )

    # ── Etapa 3a: piso legal duro, cubierto primero desde la bolsa PNFH ─────
    # El piso es 50% del VALOR NETO DISPONIBLE del departamento. El valor
    # neto disponible se obtiene escalando el recaudo del departamento a la
    # bolsa neta 2027: Recaudo[d] * (BOLSA_2027 / RECAUDO_2027_TOTAL).
    df["Piso_Legal_50"] = (
        PISO_FRACCION * df["Recaudo_2027"] * (BOLSA_2027 / RECAUDO_2027_TOTAL)
    )
    df["Faltante_Piso"] = (df["Piso_Legal_50"] - df["Recibido_Fijo"]).clip(lower=0.0)
    df["PNFH_Piso"] = df["Faltante_Piso"]

    # La bolsa PNFH descuenta los rubros fijos: Fito y Proyectos (las
    # alianzas fueron absorbidas por Proyectos_2027). El excedente de la hoja
    # Control queda dentro de la bolsa PNFH, el unico rubro no-fijo. Asi la
    # cascada reparte exactamente BOLSA_2027 en total (Total_Recibido).
    bolsa_pnfh = (
        BOLSA_2027
        - float(df["Fito_Asignado"].sum())
        - float(df["Proyectos_Asignado"].sum())
        - float(df["Otros_Alianzas"].sum())
    )
    piso_total = float(df["PNFH_Piso"].sum())
    if piso_total > bolsa_pnfh + TOL_MONTO:
        raise ValueError(
            f"Los faltantes del piso legal ({piso_total:,.0f}) superan la bolsa "
            f"PNFH ({bolsa_pnfh:,.0f}): la cascada es inviable."
        )
    remanente_3b = bolsa_pnfh - piso_total

    # ── Etapa 3b: remanente por índice de equidad y fomento especial ────────
    share = df["share_promedio_modelos"] / df["share_promedio_modelos"].sum()
    df["PNFH_Equidad"] = remanente_3b * share

    # Top-ups de fomento: llevar a los departamentos con objetivo activo
    # (ninguno hoy) a su objetivo PNFH, financiado pro-rata desde la
    # equidad de los demas departamentos.
    df["PNFH_Fomento"] = 0.0
    topups = {}
    for depto, objetivo in OBJETIVOS_FOMENTO.items():
        if objetivo is None or objetivo <= 0:
            continue
        actual = float(df.loc[df["Departamento"] == depto, "PNFH_Piso"].iloc[0]
                       + df.loc[df["Departamento"] == depto, "PNFH_Equidad"].iloc[0])
        topups[depto] = max(0.0, objetivo - actual)

    fomento_requerido = float(sum(topups.values()))
    fomento_gap = 0.0
    if fomento_requerido > TOL_MONTO:
        donantes = ~df["Departamento"].isin(OBJETIVOS_FOMENTO.keys())
        pool_donantes = float(df.loc[donantes, "PNFH_Equidad"].sum())
        if pool_donantes <= TOL_MONTO:
            # Caso degenerado: no hay equidad de donde financiar los top-ups.
            fomento_gap = fomento_requerido
        else:
            factor_fomento = min(1.0, pool_donantes / fomento_requerido)
            if factor_fomento < 1.0:
                fomento_gap = fomento_requerido * (1.0 - factor_fomento)
            for depto, topup in topups.items():
                df.loc[df["Departamento"] == depto, "PNFH_Fomento"] = topup * factor_fomento
            # Reducción proporcional en la equidad de los departamentos donantes.
            # Como su piso ya está cubierto en PNFH_Piso, nunca se afecta el piso legal.
            df.loc[donantes, "PNFH_Equidad"] *= (
                1.0 - fomento_requerido * factor_fomento / pool_donantes
            )

    # ── Totales y banderas de control ───────────────────────────────────────
    df["PNFH_Total"] = df["PNFH_Piso"] + df["PNFH_Equidad"] + df["PNFH_Fomento"]
    df["Monto_Final"] = df["Fito_Asignado"] + df["Proyectos_Asignado"] + df["PNFH_Total"]
    df["Total_Recibido"] = df["Monto_Final"] + df["Otros_Alianzas"]
    df["Cumple_Piso"] = df["Total_Recibido"] >= df["Piso_Legal_50"] - TOL_MONTO
    # Share sobre TODO lo recibido (incluye Otros): suma exactamente 1 porque
    # la cascada reparte BOLSA_2027 completa (Monto_Final + Otros).
    df["Share_Final"] = df["Total_Recibido"] / BOLSA_2027

    # Asignación teórica del modelo de equidad sin rubros fijos ni pisos.
    df["Monto_Modelo_Bruto"] = df["share_promedio_modelos"] * BOLSA_2027
    # Deprecado: el tope superior (CAP) no se aplica para priorizar el piso legal.
    df["Toca_CAP"] = False
    df["delta_vs_share_real"] = df["Share_Final"] - df["share_real"]

    metricas = {
        "bolsa_neta_2027": float(BOLSA_2027),
        "fito_total": float(df["Fito_Asignado"].sum()),
        "proyectos_total": float(df["Proyectos_Asignado"].sum()),
        "bolsa_pnfh": bolsa_pnfh,
        "pnfh_piso_total": piso_total,
        "remanente_3b": remanente_3b,
        "pnfh_equidad_total": float(df["PNFH_Equidad"].sum()),
        "pnfh_fomento_total": float(df["PNFH_Fomento"].sum()),
        "fomento_gap": fomento_gap,
        "otros_total": float(df["Otros_Alianzas"].sum()),
        "n_deptos_con_faltante_piso": int((df["Faltante_Piso"] > TOL_MONTO).sum()),
        "suma_monto_final": float(df["Monto_Final"].sum()),
        "suma_total_recibido": float(df["Total_Recibido"].sum()),
        "n_deptos_sin_piso": int((~df["Cumple_Piso"]).sum()),
    }
    return df, metricas


def construir_casos_clave(df: pd.DataFrame) -> pd.DataFrame:
    r"""Filtra departamentos clave y genera una explicación de su asignación.

    Identifica departamentos de interés particular (y el de mayor monto final)
    y evalúa el resultado de cada uno en la cascada, explicando en una frase
    sencilla si requirió auxilio de piso legal, si recibió fomento especial o
    si sus rubros fijos ya cubrían la cuota requerida.

    Args:
        df (pd.DataFrame): Tabla de asignación departamental generada por
            `ejecutar_cascada`.

    Returns:
        pd.DataFrame: Subconjunto con los departamentos analizados y la
            columna 'Lectura' con el diagnóstico descriptivo.
    """
    claves = [c for c in CASOS_CLAVE if c in set(df["Departamento"])]
    casos = df[df["Departamento"].isin(claves)].copy()
    mayor = df.loc[df["Monto_Final"].idxmax()]
    if mayor["Departamento"] not in claves:
        casos = pd.concat([casos, mayor.to_frame().T], ignore_index=True)

    def lectura(row: pd.Series) -> str:
        if not row["Cumple_Piso"]:
            return (
                "ALERTA: quedo bajo su piso legal. No deberia ocurrir: la "
                "cascada cubre los faltantes primero desde la bolsa PNFH."
            )
        if row["PNFH_Fomento"] > TOL_MONTO:
            return (
                "Recibe fomento especial PNFH (top-up sobre el remanente 3b) "
                "hasta su objetivo de politica."
            )
        if row["Recaudo_2027"] == 0:
            return (
                "Sin recaudo 2027: el piso legal es cero. Participa del "
                "reparto por indice de equidad y de las bolsas fijas."
            )
        if row["Faltante_Piso"] > TOL_MONTO:
            return (
                "Pidio piso legal (sus rubros fijos no alcanzaban el 50% del "
                "recaudo) y la bolsa PNFH lo cubrio primero."
            )
        return (
            "No requirio cobertura de piso: los rubros fijos (fito, "
            "proyectos, otros) ya superan el 50% de su recaudo."
        )

    casos["Lectura"] = casos.apply(lectura, axis=1)
    return casos


def resumen_ejecutivo(df: pd.DataFrame, metricas: dict) -> None:
    r"""Imprime en consola el resumen de resultados y balance presupuestal.

    Muestra los totales consolidados por etapa de la cascada (bolsa neta,
    fitosanitario, proyectos, PNFH piso, remanente y fomento) y el detalle
    específico para departamentos de monitoreo especial como Chocó, Sucre
    y Guaviare.

    Args:
        df (pd.DataFrame): Tabla con las asignaciones finales por departamento.
        metricas (dict): Diccionario con métricas agregadas de control.

    Returns:
        None
    """
    ancho = 78
    print("=" * ancho)
    print("T5 - CASCADA DE DISTRIBUCION 2027 (FITO -> PROYECTOS -> PNFH)")
    print("=" * ancho)
    print(f"  Bolsa neta 2027:            {metricas['bolsa_neta_2027']:>18,.0f}")
    print(f"  Etapa 1 Fitosanitario:      {metricas['fito_total']:>18,.0f}")
    print(f"  Etapa 2 Proyectos:          {metricas['proyectos_total']:>18,.0f}")
    print(f"  Etapa 3 Bolsa PNFH:         {metricas['bolsa_pnfh']:>18,.0f}")
    print(f"    3a Piso legal (50%):      {metricas['pnfh_piso_total']:>18,.0f} "
          f"({metricas['n_deptos_con_faltante_piso']} deptos con faltante)")
    print(f"    3b Remanente:             {metricas['remanente_3b']:>18,.0f}")
    print(f"       -> Equidad (indice):   {metricas['pnfh_equidad_total']:>18,.0f}")
    print(f"       -> Fomento especial:   {metricas['pnfh_fomento_total']:>18,.0f}")
    if metricas["fomento_gap"] > TOL_MONTO:
        print(f"       -> GAP fomento (sin financiar): {metricas['fomento_gap']:>15,.0f}")
    print(f"  Etapa 4 Otros/alianzas:     {metricas['otros_total']:>18,.0f}")
    print(f"  Suma Monto_Final:           {metricas['suma_monto_final']:>18,.0f}")
    print(f"  Suma Total_Recibido:        {metricas['suma_total_recibido']:>18,.0f}")

    fila = df.set_index("Departamento")
    print("-" * ancho)
    for depto in ["CHOCO", "SUCRE"]:
        r = fila.loc[depto]
        print(
            f"  {depto:10s} PNFH: piso={r['PNFH_Piso']:>13,.0f} + equidad={r['PNFH_Equidad']:>13,.0f} "
            f"+ fomento={r['PNFH_Fomento']:>13,.0f} = {r['PNFH_Total']:>13,.0f}"
        )
        print(
            f"  {'':10s} total recibido={r['Total_Recibido']:>13,.0f} "
            f"(fito={r['Fito_Asignado']:,.0f}, otros={r['Otros_Alianzas']:,.0f}, "
            f"piso={r['Piso_Legal_50']:,.0f}, cumple={r['Cumple_Piso']})"
        )
    print("=" * ancho)


def main() -> None:
    r"""Punto de entrada para ejecutar la cascada 2027 y exportar resultados.

    Carga los datos departamentales, ejecuta la cascada (modalidad única
    'completos'), guarda los tres archivos CSV de evidencia y valida las reglas
    obligatorias de balance (suma igual a la bolsa total y cumplimiento
    estricto del piso legal).

    Returns:
        None

    Raises:
        AssertionError: Si alguna verificación presupuestal no se cumple dentro
            del margen de tolerancia de $1 peso.
    """
    EVIDENCIA_DIR.mkdir(parents=True, exist_ok=True)

    tabla = cargar_datos()
    df, metricas = ejecutar_cascada(tabla)
    casos = construir_casos_clave(df)

    # Columnas finales con trazabilidad completa por etapa.
    columnas = [
        "Departamento", "Recaudo_2027", "Recaudo_Domicilio", "Piso_Legal_50",
        "share_promedio_modelos", "Monto_Modelo_Bruto",
        "Fito_Asignado", "Proyectos_Asignado", "Otros_Alianzas",
        "PNFH_Piso", "PNFH_Equidad", "PNFH_Fomento", "PNFH_Total",
        "Monto_Final", "Total_Recibido", "Share_Final",
        "Cumple_Piso", "Toca_CAP", "delta_vs_share_real",
    ]
    salida = df[columnas].rename(columns={"share_promedio_modelos": "share_modelo"})
    salida = salida.round({"Recaudo_2027": 0, "Recaudo_Domicilio": 0, "Piso_Legal_50": 0})

    metricas_df = pd.DataFrame([metricas])
    casos_col = [
        "Departamento", "Recaudo_2027", "Piso_Legal_50", "share_modelo",
        "Fito_Asignado", "Proyectos_Asignado", "Otros_Alianzas",
        "PNFH_Piso", "PNFH_Equidad", "PNFH_Fomento", "PNFH_Total",
        "Monto_Final", "Total_Recibido", "Share_Final", "Cumple_Piso",
        "Toca_CAP", "delta_vs_share_real", "Lectura",
    ]
    casos = casos.rename(columns={"share_promedio_modelos": "share_modelo"})[casos_col]
    casos = casos.round({"Recaudo_2027": 0, "Piso_Legal_50": 0})

    salida.to_csv(EVIDENCIA_DIR / "t5_asignacion_final_modelo.csv", index=False, encoding="utf-8-sig")
    metricas_df.to_csv(EVIDENCIA_DIR / "t5_metricas_restricciones.csv", index=False, encoding="utf-8-sig")
    casos.to_csv(EVIDENCIA_DIR / "t5_casos_clave.csv", index=False, encoding="utf-8-sig")

    resumen_ejecutivo(df, metricas)

    # ── Verificaciones obligatorias de balance presupuestal ─────────────────
    assert len(salida) == N_DEPTOS_MODELO
    assert salida[["Recaudo_2027", "Piso_Legal_50", "Fito_Asignado",
                   "Proyectos_Asignado", "PNFH_Total", "Monto_Final",
                   "Total_Recibido"]].isnull().sum().sum() == 0

    suma_final = float(df["Monto_Final"].sum())
    suma_otros = float(df["Otros_Alianzas"].sum())
    assert abs(suma_otros - BOLSA_OTROS_ALIANZAS) <= TOL_MONTO, (
        f"suma Otros_Alianzas={suma_otros:,.2f} != bolsa={BOLSA_OTROS_ALIANZAS:,.2f}"
    )
    assert abs(suma_final - (BOLSA_2027 - BOLSA_OTROS_ALIANZAS)) <= TOL_MONTO, (
        f"suma Monto_Final={suma_final:,.2f} != "
        f"BOLSA_2027-Otros={BOLSA_2027 - BOLSA_OTROS_ALIANZAS:,.2f}"
    )
    suma_recibido = float(df["Total_Recibido"].sum())
    assert abs(suma_recibido - BOLSA_2027) <= TOL_MONTO, (
        f"suma Total_Recibido={suma_recibido:,.2f} != BOLSA_2027={BOLSA_2027:,.2f}"
    )
    assert bool(df["Cumple_Piso"].all()), (
        "Hay departamentos bajo el piso legal: el piso es INVIOLABLE"
    )
    choco_otros = float(df.loc[df["Departamento"] == "CHOCO", "Otros_Alianzas"].iloc[0])
    assert choco_otros == float(CHOCO_ALIANZAS_FIJO), (
        f"Otros_Alianzas de CHOCO={choco_otros:,.0f} != fijo={CHOCO_ALIANZAS_FIJO:,.0f}"
    )
    assert (df["Monto_Final"] >= -TOL_MONTO).all(), "Hay montos finales negativos"
    assert (df[["PNFH_Piso", "PNFH_Equidad", "PNFH_Fomento"]] >= -TOL_MONTO).all().all(), (
        "Hay componentes PNFH negativos"
    )
    assert abs(metricas["bolsa_pnfh"] - PNFH_REMANENTE_2027) <= TOL_MONTO, (
        f"bolsa PNFH={metricas['bolsa_pnfh']:,.2f} != remanente esperado "
        f"(completos: {PNFH_REMANENTE_2027:,.2f})"
    )

    print(f"[T5 OK] 3 archivos generados en {EVIDENCIA_DIR}")
    print("[T5 OK] Verificaciones: suma Monto_Final = BOLSA_2027; "
          "todos cumplen piso; PNFH remanente coincide.")


if __name__ == "__main__":
    main()
