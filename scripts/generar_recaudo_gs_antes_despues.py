"""Genera la tabla comparativa de recaudo de Grandes Superficies antes y despues de la correccion.

Exporta la distribucion del recaudo de Grandes Superficies (GS) proyectado para 2027 bajo
la correccion metodologica de la Variante C. Compara el recaudo oficial distorsionado
por sede fiscal corporativa frente al recaudo redistribuido segun el origen real
de la produccion de frutas y hortalizas.

Para detalles sobre la metodologia de la Variante C y la reasignacion con SIPSA,
consultar `docs/scripts/metodologia_variante_c_gs_sipsa.md`.

Flujo de ejecucion:
    1. Lee la hoja 'Consolidado_Recaudo_GS' desde `results/trazabilidad_recaudo_gs_2027.xlsx`.
    2. Valida los datos fila por fila contra el archivo oficial de referencia
       `data/results/analisis_gs/gs_correccion_2027_GS_C.csv` (tolerancia de maximo
       $1 peso por redondeo).
    3. Verifica la condicion de suma cero: el total recaudado del pais se mantiene igual,
       redistribuyendo los recursos entre los 27 departamentos del modelo y San Andres.
    4. Exporta un archivo Excel con dos hojas: 'Antes_Despues_GS' con los datos planos
       y 'Definiciones_y_Checks' con la documentacion de columnas y auditoria.

Uso:
    python scripts/generar_recaudo_gs_antes_despues.py [--salida RUTA_EXCEL]
"""

import argparse
import sys
import unicodedata
from datetime import date
from pathlib import Path

import pandas as pd

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

BASE = Path(__file__).resolve().parent.parent
RUTA_TRAZABILIDAD = BASE / "results" / "trazabilidad_recaudo_gs_2027.xlsx"
RUTA_CSV_C = BASE / "data" / "results" / "analisis_gs" / "gs_correccion_2027_GS_C.csv"
RUTA_SALIDA = BASE / "results" / "recaudo_gs_antes_despues_2027.xlsx"

# Mapa de columnas de la hoja 'Consolidado_Recaudo_GS' (fila 5 = encabezados).
HOJA = "Consolidado_Recaudo_GS"
FILA_ENCABEZADOS = 4
PRIMERA_FILA = 5
COLUMNAS = {
    0: "Departamento",
    1: "En Universo Modelo",
    2: "Recaudo 2027 Antes (Oficial)",
    3: "GS Removido (Sede Fiscal)",
    4: "Recaudo Base Sin GS",
    5: "GS Origen Atribuido",
    6: "Recaudo 2027 Despues (Vigente C)",
    7: "Diferencia Neta",
    8: "Variacion %",
    9: "Piso Legal 50% Antes",
    10: "Piso Legal 50% Con GS",
    11: "Diferencia Piso",
    12: "Impacto Territorial",
}
NUMERICAS = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
ENTIDADES_ESPERADAS = 28
TOL = 1.0  # Margen de tolerancia de maximo $1 peso por redondeo numerico.
TOTAL_NACIONAL_ESPERADO = 62_078_637_795.79

DEFINICIONES = [
    ("Departamento", "Entidad (27 departamentos del universo + San Andres, excluido del modelo pero incluido para cerrar el total oficial)"),
    ("En Universo Modelo", "SÍ/NO: si la entidad entra al modelo (San Andres queda fuera por EXCLUDED_ISLAS)"),
    ("Recaudo 2027 Antes (Oficial)", "Proyeccion oficial 2027 del recaudo CFH por region de origen, con la distorsion de sede fiscal de las grandes superficies"),
    ("GS Removido (Sede Fiscal)", "Recaudo GS que se le retira a la entidad: el contabilizado en sedes corporativas, no en la region productiva"),
    ("Recaudo Base Sin GS", "Antes menos lo removido: el recaudo no-GS de la entidad"),
    ("GS Origen Atribuido", "Recaudo GS que se le devuelve segun origen real: facturas directas de cadenas + reasignacion SIPSA del mercado de Bogota (Corabastos)"),
    ("Recaudo 2027 Despues (Vigente C)", "Base sin GS + GS origen atribuido: el recaudo corregido variante C, base del piso legal que lee T5"),
    ("Diferencia Neta", "Despues - Antes: lo que gana (+) o cede (-) la entidad por la correccion"),
    ("Variacion %", "Diferencia Neta / Antes, en porcentaje"),
    ("Piso Legal 50% Antes", "Piso legal (50% del recaudo) calculado sobre el recaudo oficial sin corregir"),
    ("Piso Legal 50% Con GS", "Piso legal calculado sobre el recaudo corregido variante C (el vigente)"),
    ("Diferencia Piso", "Piso Con GS - Piso Antes"),
    ("Impacto Territorial", "Nota de lectura: ganador neto, aportante por desconcentracion, neutro, etc."),
]


def norm(s):
    """Normaliza una cadena de texto para comparaciones consistentes entre fuentes.

    Convierte el texto a mayusculas, elimina tildes y acentos, y remueve
    espacios en blanco al inicio y al final.

    Args:
        s: Texto o valor a normalizar.

    Returns:
        Cadena normalizada en mayusculas sin acentos.
    """
    return unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().upper().strip()


def cargar_tabla():
    """Lee y estructura los datos de recaudo desde el libro de trazabilidad.

    Extrae las filas correspondientes a los 28 territorios (los 27 departamentos
    del modelo mas San Andres), asigna nombres normalizados a las columnas y
    convierte las variaciones relativas a puntos porcentuales explicitos.

    Returns:
        pd.DataFrame: Tabla con las columnas de recaudo antes y despues de la
        correccion para cada departamento.
    """
    raw = pd.read_excel(RUTA_TRAZABILIDAD, sheet_name=HOJA, header=None)
    filas = []
    for i in range(PRIMERA_FILA, PRIMERA_FILA + ENTIDADES_ESPERADAS):
        fila = {}
        for j, nombre in COLUMNAS.items():
            v = raw.iat[i, j]
            if j in NUMERICAS:
                fila[nombre] = pd.to_numeric(v, errors="coerce")
            else:
                fila[nombre] = "" if pd.isna(v) else str(v)
        filas.append(fila)
    tabla = pd.DataFrame(filas)
    # El original guarda la variacion como fraccion (0.62 = +62%) y la muestra
    # con formato de celda porcentual de Excel; al reexportar plana ese formato
    # se pierde, asi que se convierte a puntos porcentuales explicitos.
    tabla["Variacion %"] = tabla["Variacion %"] * 100
    return tabla


def verificar(tabla):
    """Valida la consistencia de la tabla contra la fuente autorizada y sus reglas contables.

    Comprueba que figuren exactamente 28 entidades territoriales, que los valores
    coincidan con el CSV de referencia de la Fase 3a (admitiendo un margen maximo
    de $1 peso por redondeo) y que se cumpla la condicion de suma cero a nivel nacional.

    Args:
        tabla: DataFrame con los datos de recaudo a validar.

    Returns:
        list of tuple: Resumen de comprobaciones exitosas con sus valores para la
        hoja de auditoria.

    Raises:
        ValueError: Si falla alguna comparacion con el CSV de referencia o la
        aritmetica interna de la redistribucion.
    """
    fallos = []
    if len(tabla) != ENTIDADES_ESPERADAS:
        fallos.append(f"se esperaban {ENTIDADES_ESPERADAS} entidades, hay {len(tabla)}")

    csv = pd.read_csv(RUTA_CSV_C)
    csv["k"] = csv["Departamento"].apply(norm)
    tabla["k"] = tabla["Departamento"].apply(norm)

    for _i, fila in tabla.iterrows():
        fila_csv = csv[csv["k"] == fila["k"]]
        if fila_csv.empty:
            fallos.append(f"{fila['Departamento']}: no esta en el CSV autoritativo")
            continue
        c = fila_csv.iloc[0]
        pares = [
            ("Antes", fila["Recaudo 2027 Antes (Oficial)"], c["Recaudo_2027_oficial"]),
            ("Despues", fila["Recaudo 2027 Despues (Vigente C)"], c["Recaudo_corregido_C"]),
            ("Diferencia", fila["Diferencia Neta"], c["Recaudo_corregido_C"] - c["Recaudo_2027_oficial"]),
            ("Piso antes", fila["Piso Legal 50% Antes"], c["Piso_50_actual"]),
            ("Piso con GS", fila["Piso Legal 50% Con GS"], c["Piso_50_C"]),
        ]
        for nombre, hoja_v, csv_v in pares:
            if pd.isna(hoja_v) or pd.isna(csv_v) or abs(float(hoja_v) - float(csv_v)) > TOL:
                fallos.append(f"{fila['Departamento']}: {nombre} hoja={hoja_v} vs csv={csv_v}")

        # Aritmetica interna de la correccion
        base = float(fila["Recaudo Base Sin GS"])
        origen = float(fila["GS Origen Atribuido"])
        despues = float(fila["Recaudo 2027 Despues (Vigente C)"])
        antes = float(fila["Recaudo 2027 Antes (Oficial)"])
        removido = float(fila["GS Removido (Sede Fiscal)"])
        if abs((base + origen) - despues) > TOL:
            fallos.append(f"{fila['Departamento']}: Base + Origen != Despues")
        if abs((antes - base) - removido) > TOL:
            fallos.append(f"{fila['Departamento']}: Antes - Base != Removido")

    suma_antes = tabla["Recaudo 2027 Antes (Oficial)"].sum()
    suma_despues = tabla["Recaudo 2027 Despues (Vigente C)"].sum()
    suma_dif = tabla["Diferencia Neta"].sum()
    if abs(suma_dif) > TOL:
        fallos.append(f"cero-suma rota: suma de diferencias = {suma_dif:,.2f}")
    if abs(suma_antes - suma_despues) > TOL:
        fallos.append(f"total antes != total despues: {suma_antes:,.2f} vs {suma_despues:,.2f}")
    if abs(suma_antes - TOTAL_NACIONAL_ESPERADO) > TOL:
        fallos.append(f"total nacional inesperado: {suma_antes:,.2f}")

    if fallos:
        raise ValueError(
            "Verificacion del consolidado GS fallo (fail-closed), no se escribe nada:\n  - "
            + "\n  - ".join(fallos[:15])
        )
    return [
        ("Entidades", f"{len(tabla)} (27 universo + San Andres)"),
        ("Fila a fila vs CSV autoritativo (antes/despues/dif/pisos)", f"28/28 OK (tolerancia $1)"),
        ("Aritmetica interna (Base + Origen = Despues; Antes - Base = Removido)", "28/28 OK"),
        ("Cero-suma (suma de diferencias)", f"{suma_dif:,.2f}"),
        ("Total nacional antes = despues", f"${suma_antes:,.2f} COP"),
    ]


def agregar_total(tabla):
    """Calcula y agrega la fila de totales nacionales al final de la tabla.

    Suma los valores monetarios por columna para evidenciar el cumplimiento de la
    suma cero (diferencia neta nacional igual a cero) y calcula la variacion
    porcentual total del pais.

    Args:
        tabla: DataFrame con los datos por departamento sin incluir la fila de total.

    Returns:
        pd.DataFrame: Tabla con los datos departamentales mas la fila de TOTAL nacional.
    """
    total = {"Departamento": f"TOTAL ({len(tabla)} entidades)", "En Universo Modelo": ""}
    for col in [COLUMNAS[j] for j in NUMERICAS if j != 8]:
        total[col] = tabla[col].sum()
    suma_antes = tabla["Recaudo 2027 Antes (Oficial)"].sum()
    suma_despues = tabla["Recaudo 2027 Despues (Vigente C)"].sum()
    total["Variacion %"] = (suma_despues - suma_antes) / suma_antes * 100
    total["Impacto Territorial"] = "CERO-SUMA EXACTA"
    return pd.concat([tabla.drop(columns=["k"]), pd.DataFrame([total])], ignore_index=True)


def hoja_definiciones(checks):
    """Genera las tablas complementarias para la hoja de definiciones y auditoria.

    Crea DataFrames para la descripcion de cada columna, el registro de validaciones
    numericas ejecutadas y los metadatos de la generacion del archivo.

    Args:
        checks: Lista de tuplas con las validaciones y sus resultados.

    Returns:
        tuple of (pd.DataFrame, pd.DataFrame, pd.DataFrame): DataFrames correspondientes
        a definiciones de columnas, resultados de checks y metadatos.
    """
    definiciones = pd.DataFrame(DEFINICIONES, columns=["Columna", "Definicion"])
    checks_df = pd.DataFrame(checks, columns=["Check", "Valor"])
    metadatos = pd.DataFrame(
        [
            {"Campo": "Fuente", "Valor": "results/trazabilidad_recaudo_gs_2027.xlsx (hoja Consolidado_Recaudo_GS)"},
            {"Campo": "Verificado contra", "Valor": "data/results/analisis_gs/gs_correccion_2027_GS_C.csv (Fase 3a)"},
            {"Campo": "Regla", "Valor": "Regla Cero-Suma: el total nacional no cambia, solo se redistribuye"},
            {"Campo": "Generado", "Valor": date.today().isoformat()},
        ]
    )
    return definiciones, checks_df, metadatos


def main():
    """Ejecuta el flujo completo de generacion del reporte comparativo de recaudo.

    Procesa los argumentos de linea de comandos, valida los datos contra la
    fuente de referencia, exporta el libro Excel con los resultados y muestra en
    consola los departamentos con mayores ganancias y cesiones de recaudo.
    """
    parser = argparse.ArgumentParser(
        description="Exporta el recaudo GS antes/despues (variante C) como tabla limpia en columnas"
    )
    parser.add_argument("--salida", type=str, default=str(RUTA_SALIDA))
    args = parser.parse_args()

    print(f"[GS] Leyendo consolidado: {RUTA_TRAZABILIDAD.name}")
    tabla = cargar_tabla()
    checks = verificar(tabla)
    print("[OK] Verificacion contra el CSV autoritativo (Fase 3a): 28/28 filas OK")

    tabla_final = agregar_total(tabla)
    definiciones, checks_df, metadatos = hoja_definiciones(checks)

    ruta = Path(args.salida)
    ruta.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(ruta, engine="openpyxl") as writer:
        tabla_final.to_excel(writer, sheet_name="Antes_Despues_GS", index=False)
        definiciones.to_excel(writer, sheet_name="Definiciones_y_Checks", index=False, startrow=1)
        fila = 1 + len(definiciones) + 3
        checks_df.to_excel(writer, sheet_name="Definiciones_y_Checks", index=False, startrow=fila)
        fila += len(checks_df) + 3
        metadatos.to_excel(writer, sheet_name="Definiciones_y_Checks", index=False, startrow=fila)

    print(f"[OK] Tabla escrita: {ruta}")
    print()
    print("Mayores ganadores (Diferencia Neta):")
    top = tabla.nlargest(3, "Diferencia Neta")
    for _, f in top.iterrows():
        print(f"  {f['Departamento']:<15s} {f['Diferencia Neta']:>+18,.0f}  ({f['Variacion %']:>+7.2f}%)")
    print("Mayores cedentes:")
    top = tabla.nsmallest(3, "Diferencia Neta")
    for _, f in top.iterrows():
        print(f"  {f['Departamento']:<15s} {f['Diferencia Neta']:>+18,.0f}  ({f['Variacion %']:>+7.2f}%)")
    choco = tabla[tabla["Departamento"].astype(str).str.contains("CHOC")]
    if not choco.empty:
        f = choco.iloc[0]
        print(f"CHOCO: antes {f['Recaudo 2027 Antes (Oficial)']:,.0f} -> despues "
              f"{f['Recaudo 2027 Despues (Vigente C)']:,.0f} ({f['Impacto Territorial']})")


if __name__ == "__main__":
    main()
