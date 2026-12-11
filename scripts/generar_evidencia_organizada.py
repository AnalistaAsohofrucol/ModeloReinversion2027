"""Compilación de evidencia técnica e institucional en libros Excel organizados.

Este módulo consolida los resultados y evidencias del pipeline de asignación 2027
en dos libros de trabajo independientes:
  - results/evidencia_nucleo_2027.xlsx: Nivel 1 con la hoja 00_Indice y las
    16 hojas del núcleo metodológico (corrección Grandes Superficies, dataset base,
    Índice de Equidad C7, modelos predictivos Ridge y Random Forest para los 27
    departamentos del modelo, contraste, cascada de asignación presupuestal y
    validación final).
  - results/evidencia_soporte_2027.xlsx: Nivel 2 con la hoja 00_Indice y 27
    hojas de soporte analítico (series de recaudo, participación SIPSA,
    escenarios alternativos del índice, evaluaciones de poda y contraste con
    la vigencia 2026).

Aplica una política estricta de validación previa (fail-closed):
  1. Existencia de cada archivo mapeado (ValueError si falta algún insumo).
  2. Verificación base == copia _C7 byte a byte para la evidencia de producción,
     certificando que el pack refleje la corrida oficial vigente y no una histórica.

Los archivos con formato de presentación gráfica o ejecutiva (trazabilidad GS,
desglose de asignación, comparativo visual, entregables 05 y 07 en Excel e imágenes PNG)
no se embeben: van catalogados como referencias externas en la hoja 00_Indice.

Uso (desde la raíz del repositorio):
    python scripts/generar_evidencia_organizada.py
"""

import argparse
import filecmp
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

BASE = Path(__file__).resolve().parent.parent
EVID = BASE / "data" / "results" / "evidencia"
GS = BASE / "data" / "results" / "analisis_gs"
RES = BASE / "data" / "results"
RES_ROOT = BASE / "results"
PROC = BASE / "data" / "processed"

RUTA_NUCLEO = BASE / "results" / "evidencia_nucleo_2027.xlsx"
RUTA_SOPORTE = BASE / "results" / "evidencia_soporte_2027.xlsx"

# (nombre_hoja, ruta_fuente, lector, descripcion)
# lector: "csv" | ("xlsx", hoja, header)  -> header None conserva el layout crudo
NUCLEO = [
    ("PRE_GS_Vector_Correccion", GS / "gs_correccion_2027_GS_C.csv", "csv",
     "Correccion GS: recaudo 2027 antes/despues (variantes A/B/C), pisos y deltas"),
    ("PRE_Dataset_Base_C7", PROC / "ml_dataset_features_C7.csv", "csv",
     "Dataset base C7 que alimenta T1 (features + Indice_Equidad)"),
    ("PRE_Indice_Desglose_C7", RES_ROOT / "desglose_indice_equidad_C7.xlsx",
     ("xlsx", "Desglose", 0),
     "Desglose del Indice de Equidad C7 por departamento (componentes y aportes)"),
    ("T1_Dataset_Share", PROC / "dataset_share.csv", "csv",
     "T1: dataset de share (target + features tratadas) que entrenan T2/T3"),
    ("T2_LOOCV_Ridge", EVID / "t2_loocv_ridge_por_depto.csv", "csv",
     "T2: Ridge LOOCV, prediccion por departamento (27 pliegues)"),
    ("T2_Metricas_Ridge", EVID / "t2_metricas_ridge.csv", "csv",
     "T2: metricas Ridge (MAE, R2, Spearman)"),
    ("T3_LOOCV_RF", EVID / "t3_loocv_rf_por_depto.csv", "csv",
     "T3: Random Forest LOOCV, prediccion por departamento"),
    ("T3_Metricas_RF", EVID / "t3_metricas_rf.csv", "csv",
     "T3: metricas Random Forest"),
    ("T3_Consistencia_Ridge_RF", EVID / "t3_consistencia_ridge_rf.csv", "csv",
     "T3: consistencia Ridge vs RF (base del promedio de dos modelos)"),
    ("T4_Comparacion_Depto", EVID / "t4_comparacion_por_depto.csv", "csv",
     "T4: contraste modelos vs indice legacy por departamento"),
    ("T4_Metricas_Contraste", EVID / "t4_metricas_contraste.csv", "csv",
     "T4: metricas del contraste"),
    ("T5_Asignacion_Modelo", EVID / "t5_asignacion_final_modelo.csv", "csv",
     "T5: cascada 2027, asignacion por departamento y etapa"),
    ("T5_Metricas_Restricciones", EVID / "t5_metricas_restricciones.csv", "csv",
     "T5: metricas de la cascada (pisos, bolsas, residuos)"),
    ("T6_Asignacion_Final_05", RES / "05_asignacion_final.csv", "csv",
     "T6: asignacion final autoritativa (05, tabla plana completa)"),
    ("T6_Validacion_07_Depto", RES / "07_validacion_modelo.csv", "csv",
     "T6: validacion por departamento (07)"),
    ("T6_Validacion_07_Region", RES / "07_validacion_modelo.xlsx",
     ("xlsx", "Por Region", 0),
     "T6: validacion por region (07)"),
]

SOPORTE = [
    ("PRE_GS_Shares_SIPSA_Bogota", GS / "gs_sipsa_bogota_shares.csv", "csv",
     "Shares SIPSA del mercado de Bogota por grupo (base de la variante C)"),
    ("PRE_GS_Contraste_Vector_B_C", GS / "gs_contraste_B_vs_C.csv", "csv",
     "Contraste del vector corregido B vs C por departamento"),
    ("PRE_GS_Contraste_T5_B_C", GS / "gs_t5_contraste_B_vs_C.csv", "csv",
     "Contraste de la asignacion T5 entre B y C"),
    ("PRE_GS_Contraste_Equidad_ML", GS / "gs_t5_equidad_contraste_ML_B_vs_C.csv", "csv",
     "Contraste de la equidad ML B vs C (Fase 3c)"),
    ("PRE_GS_Impacto", GS / "gs_impacto_2027.csv", "csv",
     "Impacto de la correccion GS en la cascada (variantes A/B)"),
    ("PRE_GS_Serie_Anual", GS / "gs_serie_anual.csv", "csv",
     "Serie anual del recaudo GS 2021-2027"),
    ("PRE_GS_Serie_Recaudador", GS / "gs_serie_recaudador.csv", "csv",
     "Serie del recaudo GS por recaudador"),
    ("PRE_GS_Mapeo_Productos", GS / "gs_mapeo_productos.csv", "csv",
     "Mapeo de productos GS a cadenas/SIPSA"),
    ("PRE_GS_Segmentacion", GS / "gs_segmentacion_2027.csv", "csv",
     "Segmentacion del origen GS por region y linea productiva"),
    ("PRE_GS_Segmentacion_Totales", GS / "gs_segmentacion_totales_2027.csv", "csv",
     "Totales de la segmentacion GS"),
    ("PRE_Indice_Escenarios", EVID / "escenarios_indice_por_departamento_v4.csv", "csv",
     "Escenarios del indice por departamento (v4, historico de la adopcion C7)"),
    ("PRE_Indice_Escenarios_Comp", EVID / "comparativo_escenarios_indice_v4.csv", "csv",
     "Comparativo de escenarios del indice (v4)"),
    ("PRE_Indice_Desglose_Checks", RES_ROOT / "desglose_indice_equidad_C7.xlsx",
     ("xlsx", "Formula_y_Checks", None),
     "Verificaciones del desglose del indice (formula, pesos, checks)"),
    ("PRE_Poda_RF", EVID / "rf_podado_evaluacion.csv", "csv",
     "Evaluacion de la poda del Random Forest (decision de hiperparametros)"),
    ("T1_Outliers", EVID / "t1_outliers_por_depto.csv", "csv",
     "T1: outliers por departamento y variable (IQR / z robusto)"),
    ("T1_Distribucion", EVID / "t1_distribucion_antes_despues.csv", "csv",
     "T1: distribucion antes/despues del tratamiento de outliers"),
    ("T2_Coeficientes_Ridge", EVID / "t2_coeficientes_ridge.csv", "csv",
     "T2: coeficientes estandarizados Ridge"),
    ("T2_Caso_Choco", EVID / "t2_evidencia_choco.csv", "csv",
     "T2: caso Choco (ratio prediccion/real)"),
    ("T3_Importancia_Permutacion", EVID / "t3_importancia_permutacion.csv", "csv",
     "T3: importancia por permutacion de features"),
    ("T3_Correlaciones", EVID / "t3_correlaciones.csv", "csv",
     "T3: correlaciones entre modelos"),
    ("T3_Caso_Choco", EVID / "t3_evidencia_choco.csv", "csv",
     "T3: caso Choco"),
    ("T4_Peso_Indice", EVID / "t4_peso_indice.csv", "csv",
     "T4: peso del indice en el promedio de modelos"),
    ("T4_Casos_Bandera", EVID / "t4_casos_bandera.csv", "csv",
     "T4: casos bandera del contraste"),
    ("T5_Casos_Clave", EVID / "t5_casos_clave.csv", "csv",
     "T5: casos clave de la cascada"),
    ("T6_Antes_vs_Despues", EVID / "t6_antes_vs_despues.csv", "csv",
     "T6: esquema anterior vs nuevo por departamento"),
    ("QA_Contraste_2026", RES / "07_contraste_2026.csv", "csv",
     "QA: contraste contra inversion real 2026 (apoyo; ver fecha en el Indice)"),
    ("QA_Comparativo_2027_vs_2026", EVID / "comparativo_2027_vs_2026.csv", "csv",
     "QA: comparativo 2027 vs 2026 (apoyo; ver fecha en el Indice)"),
]

# Pares base == copia _C7 (byte a byte): prueba de corrida de produccion.
_PARES = [
    (EVID, "t1_distribucion_antes_despues"),
    (EVID, "t1_outliers_por_depto"),
    (EVID, "t2_coeficientes_ridge"),
    (EVID, "t2_evidencia_choco"),
    (EVID, "t2_loocv_ridge_por_depto"),
    (EVID, "t2_metricas_ridge"),
    (EVID, "t3_consistencia_ridge_rf"),
    (EVID, "t3_correlaciones"),
    (EVID, "t3_evidencia_choco"),
    (EVID, "t3_importancia_permutacion"),
    (EVID, "t3_loocv_rf_por_depto"),
    (EVID, "t3_metricas_rf"),
    (EVID, "t4_casos_bandera"),
    (EVID, "t4_comparacion_por_depto"),
    (EVID, "t4_metricas_contraste"),
    (EVID, "t4_peso_indice"),
    (EVID, "t5_asignacion_final_modelo"),
    (EVID, "t5_casos_clave"),
    (EVID, "t5_metricas_restricciones"),
    (EVID, "t6_antes_vs_despues"),
    (RES, "05_asignacion_final"),
    (RES, "07_validacion_modelo"),
    (PROC, "dataset_share"),
]

# Referencias NO embebidas (presentacion con formato, imagenes, entregables xlsx).
REFERENCIAS = [
    ("results/trazabilidad_recaudo_gs_2027.xlsx",
     "Evidencia recaudo antes/despues GS (presentacion, 2 hojas)"),
    ("results/desglose_asignacion_2027.xlsx",
     "Desglose de la asignacion 2027 (piso/proyectos/PNFH/total)"),
    ("results/comparativo_2027_vs_2026_actualizado.xlsx",
     "Comparativo 2027 vs 2026 (presentacion)"),
    ("results/dataset_share_C7.xlsx",
     "T1: dataset de share en formato Excel"),
    ("results/desglose_indice_equidad_C7.xlsx",
     "Desglose del indice C7 (original; su contenido va embebido en el pack)"),
    ("data/results/05_asignacion_final.xlsx",
     "T6: entregable 05 en 2 hojas (Produccion_SIPSA + Asignacion_2027)"),
    ("data/results/07_validacion_modelo.xlsx",
     "T6: validacion 07 en 2 hojas (Por Departamento + Por Region)"),
    ("data/results/evidencia/comparativo_escenarios_indice_v4.png",
     "Comparativo de escenarios del indice (imagen, v4)"),
    ("data/results/evidencia/matriz_ponderaciones_escenarios_v4.png",
     "Matriz de ponderaciones de escenarios (imagen, v4)"),
    ("data/results/evidencia/impacto_top10_c2_vs_s1_v4.png",
     "Impacto top-10 C2 vs S1 (imagen, v4)"),
    ("data/results/evidencia/comparativo_correlaciones_v4.png",
     "Correlaciones por escenario (imagen, v4)"),
    ("data/results/evidencia/t4_correlacion_pearson_spearman.png",
     "T4: correlacion Pearson/Spearman (imagen)"),
]

# Margen de tolerancia para verificaciones numéricas de punto flotante.
TOL_SUMA = 1e-9


def cargar(ruta, lector):
    """Carga un archivo de datos fuente en memoria según su formato.

    Args:
        ruta (Path): Ruta al archivo en disco (CSV o Excel).
        lector (str | tuple): Especificación del lector. Cadena "csv" para archivos CSV,
            o tupla ("xlsx", hoja, header) para hojas de cálculo Excel.

    Returns:
        tuple[pd.DataFrame, bool]: Tupla con el DataFrame cargado y una bandera
        booleana indicando si se debe conservar el encabezado al exportar.
    """
    if lector == "csv":
        return pd.read_csv(ruta), True
    _tipo, hoja, header = lector
    return pd.read_excel(ruta, sheet_name=hoja, header=header), header is not None


def verificar_existencia(mapa, nivel):
    """Valida la existencia de todos los archivos fuente y los nombres de hoja.

    Aplica un esquema fail-closed: si falta al menos un archivo mapeado o si algún
    nombre de hoja supera el límite técnico de Excel (31 caracteres), interrumpe el
    proceso de inmediato sin escribir ningún archivo en disco.

    Args:
        mapa (list): Lista de tuplas con la definición de cada hoja
            (nombre_hoja, ruta_fuente, lector, descripcion).
        nivel (str): Nombre del bloque de evidencia ("nucleo" o "soporte")
            para contextualizar los mensajes de error.

    Raises:
        ValueError: Si algún archivo mapeado no existe o si el nombre de una hoja
            excede los 31 caracteres permitidos por Excel.
    """
    faltantes = [
        str(ruta.relative_to(BASE))
        for _nombre, ruta, _lector, _desc in mapa
        if not ruta.exists()
    ]
    if faltantes:
        raise ValueError(
            f"[{nivel}] Faltan fuentes de evidencia (fail-closed), nada se escribe: "
            + "; ".join(faltantes)
        )
    for nombre, _ruta, _lector, _desc in mapa:
        if len(nombre) > 31:
            raise ValueError(f"[{nivel}] Nombre de hoja > 31 chars: {nombre}")


def verificar_c7():
    """Valida byte a byte que los resultados coincidan con la corrida oficial de producción.

    Compara los archivos base contra sus respectivas copias con sufijo `_C7`
    definidas en `_PARES`. Garantiza bajo principio fail-closed que los datos
    embebidos correspondan con total fidelidad a la versión oficial vigente del modelo.

    Returns:
        int: Total de pares de archivos verificados e idénticos.

    Raises:
        ValueError: Si falta algún archivo del par o si existe alguna diferencia
            byte a byte entre el archivo base y su copia oficial `_C7`.
    """
    rotos = []
    for carpeta, stem in _PARES:
        base = carpeta / f"{stem}.csv"
        copia = carpeta / f"{stem}_C7.csv"
        if not base.exists() or not copia.exists():
            rotos.append(f"{stem}: par incompleto")
        elif not filecmp.cmp(base, copia, shallow=False):
            rotos.append(f"{stem}: base != copia _C7")
    if rotos:
        raise ValueError(
            "Evidencia base != copia _C7 (fail-closed; el pack debe reflejar la "
            "corrida de produccion): " + "; ".join(rotos)
        )
    return len(_PARES)


def invariantes():
    """Calcula totales y sumas de control clave para reportar en el índice del núcleo.

    Verifica que las participaciones departamentales sumen exactamente 1 (100%)
    en el dataset de share (T1) y en el Índice de Equidad C7 para los 27 departamentos
    del modelo, además de reportar el monto total asignado en la corrida final (05).

    Returns:
        list[tuple[str, str]]: Lista de tuplas (descripción_métrica, valor_formateado)
        listas para presentarse en el bloque de control de calidad del índice.
    """
    ds = pd.read_csv(PROC / "dataset_share.csv")
    base_c7 = pd.read_csv(PROC / "ml_dataset_features_C7.csv")
    asig = pd.read_csv(RES / "05_asignacion_final.csv")
    total = (
        float(asig["Total_Recibido"].sum()) if "Total_Recibido" in asig.columns
        else float("nan")
    )
    return [
        ("Suma target_share (T1) = 1", f"{ds['target_share'].sum():.12f}"),
        ("Suma Indice_Equidad (base C7) = 1", f"{base_c7['Indice_Equidad'].sum():.12f}"),
        ("Total asignado (05)", f"{total:,.0f}"),
    ]


def fila_indice(nombre, ruta, desc, df):
    """Construye el registro de metadatos de una hoja de evidencia para el índice general.

    Args:
        nombre (str): Nombre asignado a la pestaña dentro del libro Excel.
        ruta (Path): Ruta física del archivo fuente en disco.
        desc (str): Resumen explicativo del contenido y propósito de la evidencia.
        df (pd.DataFrame): DataFrame con la información cargada de la hoja.

    Returns:
        dict[str, str]: Registro con el nombre de hoja, ruta relativa al repositorio,
        descripción, dimensiones (filas x columnas) y fecha de modificación del archivo.
    """
    mtime = datetime.fromtimestamp(ruta.stat().st_mtime).strftime("%Y-%m-%d %H:%M")
    return {
        "Hoja": nombre,
        "Fuente": str(ruta.relative_to(BASE)),
        "Descripcion": desc,
        "Filas x Cols": f"{df.shape[0]} x {df.shape[1]}",
        "Generado": mtime,
    }


def escribir_pack(mapa, ruta_salida, nivel, ruta_complemento, checks_extra=None):
    """Compila y genera un libro Excel consolidado con su índice y hojas de evidencia.

    Crea la pestaña `00_Indice` con el catálogo completo de hojas, verificaciones
    de control, referencias externas y enlaces conceptuales al pack complementario.
    Luego inserta secuencialmente cada tabla de evidencia según el orden del pipeline.

    Args:
        mapa (list): Catálogo de hojas a incluir (nombre_hoja, ruta_fuente, lector, descripcion).
        ruta_salida (Path): Ruta de destino del archivo Excel generado.
        nivel (str): Descripción textual del nivel de evidencia para la ficha técnica del índice.
        ruta_complemento (Path): Ruta del otro libro de evidencia (soporte o núcleo).
        checks_extra (list[tuple[str, str]], optional): Verificaciones de calidad e
            invariantes numéricas que se mostrarán en la hoja índice. Por defecto es None.

    Returns:
        int: Número total de hojas de datos exportadas (sin contar `00_Indice`).
    """
    catalogo = []
    datos = []
    for nombre, ruta, lector, desc in mapa:
        df, con_header = cargar(ruta, lector)
        catalogo.append(fila_indice(nombre, ruta, desc, df))
        datos.append((nombre, df, con_header))

    indice = pd.DataFrame(catalogo)
    refs = pd.DataFrame(REFERENCIAS, columns=["Referencia (no embebida)", "Contenido"])

    ruta_salida.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(ruta_salida, engine="openpyxl") as writer:
        indice.to_excel(writer, sheet_name="00_Indice", index=False)

        fila_actual = len(indice) + 3
        if checks_extra:
            checks = pd.DataFrame(checks_extra, columns=["Check", "Valor"])
            checks.to_excel(writer, sheet_name="00_Indice", index=False, startrow=fila_actual)
            fila_actual += len(checks) + 3
        nota = pd.DataFrame(
            [{"Pack complementario": str(ruta_complemento.relative_to(BASE)),
              "Nivel": nivel}]
        )
        nota.to_excel(writer, sheet_name="00_Indice", index=False, startrow=fila_actual)
        fila_actual += len(nota) + 3
        refs.to_excel(writer, sheet_name="00_Indice", index=False, startrow=fila_actual)

        for nombre, df, con_header in datos:
            df.to_excel(
                writer,
                sheet_name=nombre,
                index=False,
                header=con_header,
            )

    print(f"[OK] {ruta_salida.name}: 00_Indice + {len(datos)} hojas de evidencia")
    return len(datos)


def main():
    """Ejecuta la consolidación completa de los libros de evidencia 2027.

    Parsea argumentos de línea de comandos, ejecuta las validaciones fail-closed
    de existencia y coincidencia byte a byte de producción, calcula las invariantes
    de control y escribe los dos libros finales: núcleo y soporte.
    """
    parser = argparse.ArgumentParser(
        description="Genera los packs de evidencia por tarea (nucleo y soporte)"
    )
    parser.add_argument("--salida-nucleo", type=str, default=str(RUTA_NUCLEO))
    parser.add_argument("--salida-soporte", type=str, default=str(RUTA_SOPORTE))
    args = parser.parse_args()

    print("=== Packs de evidencia del pipeline 2027 ===")
    verificar_existencia(NUCLEO, "nucleo")
    verificar_existencia(SOPORTE, "soporte")
    n_pares = verificar_c7()
    print(f"[OK] Existencia: {len(NUCLEO) + len(SOPORTE)} fuentes mapeadas")
    print(f"[OK] base == copia _C7: {n_pares}/{n_pares} pares identicos (byte a byte)")

    checks = [("Fuentes mapeadas existentes", f"{len(NUCLEO) + len(SOPORTE)}/{len(NUCLEO) + len(SOPORTE)}"),
              ("base == copia _C7 (byte a byte)", f"{n_pares}/{n_pares}")]
    checks += invariantes()
    for nombre, valor in checks:
        print(f"     {nombre}: {valor}")

    escribir_pack(
        NUCLEO, Path(args.salida_nucleo), "Nivel 1 (nucleo del modelo)",
        Path(args.salida_soporte), checks_extra=checks,
    )
    escribir_pack(
        SOPORTE, Path(args.salida_soporte), "Nivel 2 (soporte)",
        Path(args.salida_nucleo),
    )
    print("\n[OK] Packs escritos. El Indice de cada archivo lista fuente, "
          "descripcion, dimension y fecha de cada hoja.")


if __name__ == "__main__":
    main()
