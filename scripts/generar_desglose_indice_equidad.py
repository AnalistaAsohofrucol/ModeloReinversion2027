r"""Genera el desglose auditable del Indice de Equidad (C7) para los 27 departamentos del modelo.

Lee el dataset de distribucion del escenario C7 y desglosa, por departamento,
las materias primas, sus 5 componentes y los aportes ponderados correspondientes.
Esto permite auditar con total transparencia como se construye cada fraccion del
indice final a partir de los datos base:

    Indice_Equidad_C7 = 0.30*sP + 0.25*sS + 0.15*sF + 0.15*sIPM + 0.15*sInst

Donde las 5 componentes corresponden a:
  - sP: Produccion agricola departamental (EVAS / UPRA).
  - sS: Abastecimiento en mercados mayoristas (DANE - SIPSA).
  - sF: Fomento territorial por excedente de recaudo en origen.
  - sIPM: Vulnerabilidad socioeconomica (Pobreza Multidimensional DANE 2025).
  - sInst: Desempeno institucional territorial (DNP 2025).

Para el detalle de la formulacion matematica y su sustento conceptual,
consultar docs/scripts/metodologia_indice_equidad.md.

El proceso recomputa cada componente desde las columnas base del dataset y
aplica controles estrictos (fail-closed) que detienen la ejecucion si la
reconstruccion no coincide con el valor original (tolerancia numerica de redondeo de 1e-9).

Salidas:
  results/desglose_indice_equidad_C7.xlsx
    - Hoja 'Desglose': fila por departamento con materias primas, componentes,
      aportes ponderados, indices y fila de TOTAL.
    - Hoja 'Formula_y_Checks': ponderaciones, formulas, validaciones y metadatos.

Uso:
    python scripts/generar_desglose_indice_equidad.py
    python scripts/generar_desglose_indice_equidad.py --dataset data/processed/dataset_share_C7.csv
"""

import argparse
import sys
from datetime import date
from pathlib import Path

import sys as _sys
from pathlib import Path as _Path
_sys.path.insert(0, str(_Path(__file__).resolve().parents[1]))
from src.config import N_DEPTOS_MODELO, EXCLUDED_SIN_RECAUDO  # noqa: E402
import pandas as pd

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

BASE = Path(__file__).resolve().parent.parent
RUTA_DATASET = BASE / "data" / "processed" / "dataset_share_C7.csv"
RUTA_SALIDA = BASE / "results" / "desglose_indice_equidad_C7.xlsx"

# Pesos del escenario C7 (adoptado 2026-09-21; ver docs/escenarios_indice_equidad.md).
PESOS = {"sP": 0.30, "sS": 0.25, "sF": 0.15, "sIPM": 0.15, "sInst": 0.15}
FORMULA = "Indice_Equidad_C7 = 0.30*sP + 0.25*sS + 0.15*sF + 0.15*sIPM + 0.15*sInst"
DEPTOS_ESPERADOS = N_DEPTOS_MODELO

# Margen de redondeo numerico aceptable (1e-9, practicamente cero por aritmetica flotante)
TOLERANCIA_SUMA = 1e-9
TOLERANCIA_INDICE = 1e-9

COMPONENTES = ["sP", "sS", "sF", "sIPM", "sInst"]
MATERIAS_PRIMAS = [
    "Produccion_EVAS",
    "Volumen_SIPSA_Total",
    "Recaudo_Origen_Antes",
    "Recaudo_Domicilio",
    "Fuga_Positiva_Origen",
    "IPM_2025",
    "Indice_Institucional",
]


def construir_desglose(ds):
    """Recomputa las 5 componentes y sus aportes ponderados por departamento.

    A partir de las materias primas del dataset, normaliza cada componente para
    que sume 1 a nivel nacional y multiplica cada una por su peso del escenario
    C7, reconstruyendo el Indice de Equidad por departamento.

    Args:
        ds (pd.DataFrame): Dataset procesado de participaciones (share C7) con
            las columnas base de produccion, SIPSA, recaudo, IPM e institucional.

    Returns:
        pd.DataFrame: Tabla con materias primas, componentes normalizadas,
            aportes ponderados, indice reconstruido y comparacion con el dataset original.
    """
    desglose = pd.DataFrame(index=ds.index)
    desglose["Departamento"] = ds["Departamento"]

    # Materias primas (columnas del dataset, sin transformar)
    desglose["Produccion_EVAS"] = ds["Produccion_EVAS"]
    desglose["Volumen_SIPSA_Total"] = ds["Volumen_SIPSA_Total"]
    desglose["Recaudo_Origen_Antes"] = ds["Recaudo_Origen_Antes"]
    desglose["Recaudo_Domicilio"] = ds["Recaudo_Domicilio"]
    fuga_positiva = (ds["Recaudo_Origen_Antes"] - ds["Recaudo_Domicilio"]).clip(lower=0)
    desglose["Fuga_Positiva_Origen"] = fuga_positiva
    desglose["IPM_2025"] = ds["IPM_2025"]
    desglose["Indice_Institucional"] = ds["Indice_Institucional"]

    # Componentes (shares normalizados a 1)
    desglose["sP"] = ds["Produccion_EVAS"] / ds["Produccion_EVAS"].sum()
    desglose["sS"] = ds["Volumen_SIPSA_Total"] / ds["Volumen_SIPSA_Total"].sum()
    desglose["sF"] = fuga_positiva / fuga_positiva.sum()
    desglose["sIPM"] = ds["IPM_2025"] / ds["IPM_2025"].sum()
    desglose["sInst"] = ds["Indice_Institucional"] / ds["Indice_Institucional"].sum()

    # Aportes ponderados: cada punto del indice queda explicado
    for comp in COMPONENTES:
        desglose[f"Aporte_{comp} ({PESOS[comp]:.2f})"] = PESOS[comp] * desglose[comp]

    desglose["Indice_Equidad_Reconstruido"] = sum(
        PESOS[comp] * desglose[comp] for comp in COMPONENTES
    )

    # Referencia cruzada contra la columna del dataset
    if "Indice_Equidad" in ds.columns:
        desglose["Indice_Equidad_Dataset"] = ds["Indice_Equidad"]
        desglose["Diferencia"] = (
            desglose["Indice_Equidad_Reconstruido"] - ds["Indice_Equidad"]
        )

    return desglose


def verificar(desglose):
    """Ejecuta validaciones estrictas sobre sumas, reconstruccion y departamentos.

    Verifica que cada componente y el indice sumen 1 (margen de redondeo de 1e-9),
    que el indice reconstruido coincida con el dataset original y que esten presentes
    los 27 departamentos del modelo.

    Args:
        desglose (pd.DataFrame): Tabla con componentes e indice reconstruido.

    Returns:
        list of tuple: Lista de tuplas (nombre_check, valor_formateado, estado_bool)
            con el resultado de cada prueba.
    """
    filas = []
    for comp in COMPONENTES:
        suma = desglose[comp].sum()
        filas.append(
            (f"Suma {comp} = 1", f"{suma:.12f}", abs(suma - 1.0) < TOLERANCIA_SUMA)
        )
    suma_idx = desglose["Indice_Equidad_Reconstruido"].sum()
    filas.append(
        ("Suma Indice_Equidad = 1", f"{suma_idx:.12f}", abs(suma_idx - 1.0) < TOLERANCIA_SUMA)
    )
    if "Diferencia" in desglose.columns:
        max_diff = desglose["Diferencia"].abs().max()
        filas.append(
            (
                "max |Reconstruido - Indice_Equidad dataset| <= 1e-9",
                f"{max_diff:.3e}",
                max_diff <= TOLERANCIA_INDICE,
            ),
        )
    n = len(desglose)
    filas.append((f"Departamentos = {DEPTOS_ESPERADOS}", str(n), n == DEPTOS_ESPERADOS))
    return filas


def agregar_fila_total(desglose):
    """Agrega una fila de totales al final del desglose para facilitar la lectura.

    Suma las columnas numericas para comprobar que los valores agregados
    coincidan con los totales nacionales esperados.

    Args:
        desglose (pd.DataFrame): Tabla de desglose departamental.

    Returns:
        pd.DataFrame: Copia de la tabla con la fila 'TOTAL (27 deptos)' al final.
    """
    total = {"Departamento": f"TOTAL ({len(desglose)} deptos)"}
    for col in desglose.columns:
        if col == "Departamento":
            continue
        if pd.api.types.is_numeric_dtype(desglose[col]):
            total[col] = desglose[col].sum()
    return pd.concat(
        [desglose, pd.DataFrame([total], columns=desglose.columns)],
        ignore_index=True,
    )


def hoja_formula_y_checks(ruta_dataset, checks):
    """Construye las tablas de definiciones, validaciones y metadatos para el reporte.

    Prepara los DataFrames que se escribiran en la hoja 'Formula_y_Checks' de Excel,
    documentando la formula aplicada, las fuentes de datos y el estado de cada prueba.

    Args:
        ruta_dataset (Path or str): Ruta del archivo de datos de origen.
        checks (list of tuple): Resultados de las validaciones de calidad.

    Returns:
        tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]: Tupla con los DataFrames
            (definiciones, checks_df, metadatos).
    """
    definiciones = pd.DataFrame(
        [
            {
                "Componente": "sP",
                "Definicion": "Produccion_EVAS / Sum(Produccion_EVAS)",
                "Peso": PESOS["sP"],
                "Fuente": "Produccion EVAS",
            },
            {
                "Componente": "sS",
                "Definicion": "Volumen_SIPSA_Total / Sum(Volumen_SIPSA_Total)",
                "Peso": PESOS["sS"],
                "Fuente": "Abastecimiento SIPSA",
            },
            {
                "Componente": "sF",
                "Definicion": "max(0, Recaudo_Origen_Antes - Recaudo_Domicilio) / Sum(...)",
                "Peso": PESOS["sF"],
                "Fuente": "Fuga de sede fiscal (fomento)",
            },
            {
                "Componente": "sIPM",
                "Definicion": "IPM_2025 / Sum(IPM_2025)",
                "Peso": PESOS["sIPM"],
                "Fuente": "IPM departamental DANE 2025",
            },
            {
                "Componente": "sInst",
                "Definicion": "Indice_Institucional / Sum(Indice_Institucional)",
                "Peso": PESOS["sInst"],
                "Fuente": "Desempeno institucional DNP 2025",
            },
        ]
    )
    checks_df = pd.DataFrame(checks, columns=["Check", "Valor", "OK"])
    metadatos = pd.DataFrame(
        [
            {"Campo": "Formula", "Valor": FORMULA},
            {"Campo": "Dataset origen", "Valor": str(ruta_dataset)},
            {"Campo": "Escenario", "Valor": "C7 (adoptado 2026-09-21)"},
            {"Campo": "Generado", "Valor": date.today().isoformat()},
        ]
    )
    return definiciones, checks_df, metadatos


def imprimir_resumen(desglose, checks):
    """Imprime en consola un resumen con validaciones, departamentos lideres y casos clave.

    Muestra el estado de cada prueba, los tres departamentos con mayor indice
    de equidad y el detalle particular del departamento del Choco como caso vigilado.

    Args:
        desglose (pd.DataFrame): Tabla con componentes e indices calculados.
        checks (list of tuple): Lista de tuplas con el resultado de las validaciones.
    """
    print("=== Desglose del Indice de Equidad C7 por departamento ===")
    for nombre, valor, ok in checks:
        print(f"  {'OK   ' if ok else 'FALLO'} {nombre}: {valor}")
    print()
    print("Top 3 por Indice_Equidad:")
    top = desglose.nlargest(3, "Indice_Equidad_Reconstruido")
    for _, fila in top.iterrows():
        print(
            f"  {fila['Departamento']:<20s} indice = {fila['Indice_Equidad_Reconstruido']:.6f}"
        )
    print()
    choco = desglose[desglose["Departamento"].str.upper().str.contains("CHOC", na=False)]
    if not choco.empty:
        fila = choco.iloc[0]
        print("CHOCO (caso vigilado):")
        for comp in COMPONENTES:
            print(f"  {comp:<5s} = {fila[comp]:.6f}  ->  aporte {PESOS[comp]:.2f}*{comp} = {PESOS[comp] * fila[comp]:.6f}")
        print(f"  Indice_Equidad = {fila['Indice_Equidad_Reconstruido']:.6f}")


def main():
    """Punto de entrada principal para generar el archivo de desglose del Indice de Equidad.

    Carga el dataset de participaciones, reconstruye las componentes, valida los
    resultados de forma estricta (fail-closed) y exporta el libro Excel de auditoria.

    Raises:
        ValueError: Si alguna de las validaciones numericas o de departamentos falla.
    """
    parser = argparse.ArgumentParser(
        description="Genera el desglose por departamento del Indice de Equidad C7 (xlsx)"
    )
    parser.add_argument(
        "--dataset",
        type=str,
        default=str(RUTA_DATASET),
        help="Ruta al dataset de share (por defecto: data/processed/dataset_share_C7.csv)",
    )
    parser.add_argument(
        "--salida",
        type=str,
        default=str(RUTA_SALIDA),
        help="Ruta del xlsx de salida (por defecto: results/desglose_indice_equidad_C7.xlsx)",
    )
    args = parser.parse_args()

    ruta_dataset = Path(args.dataset)
    ruta_salida = Path(args.salida)

    print(f"[Desglose] Leyendo dataset: {ruta_dataset}")
    ds = pd.read_csv(ruta_dataset)

    desglose = construir_desglose(ds)
    checks = verificar(desglose)

    ok_checks = all(ok for _, _, ok in checks)
    if not ok_checks:
        for nombre, valor, ok in checks:
            if not ok:
                print(f"[FALLO] {nombre}: {valor}")
        raise ValueError(
            "La verificacion fallo (fail-closed): el dataset no reproduce la "
            "formula C7; no se escribe ningun archivo."
        )

    desglose_con_total = agregar_fila_total(desglose)
    definiciones, checks_df, metadatos = hoja_formula_y_checks(ruta_dataset, checks)

    ruta_salida.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(ruta_salida, engine="openpyxl") as writer:
        desglose_con_total.to_excel(writer, sheet_name="Desglose", index=False)
        definiciones.to_excel(
            writer, sheet_name="Formula_y_Checks", index=False, startrow=1
        )
        fila_checks = 1 + len(definiciones) + 3
        checks_df.to_excel(
            writer,
            sheet_name="Formula_y_Checks",
            index=False,
            startrow=fila_checks,
        )
        fila_meta = fila_checks + len(checks_df) + 3
        metadatos.to_excel(
            writer,
            sheet_name="Formula_y_Checks",
            index=False,
            startrow=fila_meta,
        )

    print(f"\n[OK] Desglose escrito: {ruta_salida}")
    imprimir_resumen(desglose, checks)


if __name__ == "__main__":
    main()
