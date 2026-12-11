#!/usr/bin/env python
r"""Proyección de recaudo en origen por departamento a 2027 mediante regresión lineal OLS.

Estima el recaudo esperado para 2027 en los 27 departamentos del modelo a partir
de la serie histórica 2021-2026, segmentando la información en grupos de frutas
y hortalizas. Ajusta un modelo de regresión por mínimos cuadrados ordinarios (OLS)
por departamento y variable; si el ajuste estadístico no alcanza el umbral de
confianza (R² < 0.30) o si se cuenta con menos de 3 observaciones, aplica métodos
de respaldo como el promedio de los últimos dos años (2025-2026) o el último valor
conocido, garantizando que ninguna proyección sea negativa.

Para consultar la formulación matemática detallada, la restricción de no negatividad
y los criterios de calidad de ajuste (umbral R²), consulte:
    docs/scripts/metodologia_proyeccion_origen.md

Uso:
    python scripts/proyectar_origen_2027.py
    python scripts/proyectar_origen_2027.py --skip-plots
"""

import argparse
import os
import sys

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import statsmodels.api as sm

# Rutas base del proyecto
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from src.wrangling import structural_split, clean_depto_name

# Rutas de entrada y salida de datos
ORIGEN_FILE = os.path.join("data", "RECAUDO_ORIGEN_2021_2026.xlsx")
DEFAULT_OUTPUT = os.path.join("results", "proyeccion_origen_2027")

R2_THRESHOLD = 0.3

SHEETS = {
    "RecaudoOrigen2021": 2021,
    "RecaudoOrigen2022": 2022,
    "RecaudoOrigen2023": 2023,
    "RecaudoOrigen2024": 2024,
    "RecaudoOrigen2025": 2025,
    "Proyección RecaudoOrigen2026": 2026,
}


def load_origen_year(filepath: str, sheet_name: str) -> pd.DataFrame:
    """Carga los datos anuales de recaudo en origen y calcula los totales departamentales.

    Lee una hoja específica del archivo histórico, aplica la división estructural
    para separar los valores de frutas y hortalizas, y agrupa los resultados por
    nombre normalizado de departamento sumando sus respectivos valores.

    Args:
        filepath: Ruta al archivo Excel con los registros históricos de recaudo.
        sheet_name: Nombre de la hoja de cálculo correspondiente al año a procesar.

    Returns:
        DataFrame agregado a nivel de departamento con columnas para el recaudo de
        frutas, hortalizas y el total sumado.
    """
    raw = pd.read_excel(filepath, sheet_name=sheet_name)
    split = structural_split(raw)
    agg = split.groupby("Departamento_Limpio").agg(
        Recaudo_Frutas=("Recaudo_Frutas", "sum"),
        Recaudo_Hortalizas=("Recaudo_Hortalizas", "sum"),
    ).reset_index()
    agg["Recaudo_Total"] = agg["Recaudo_Frutas"] + agg["Recaudo_Hortalizas"]
    return agg


def fit_ols(year_vals, value_vals) -> tuple:
    r"""Ajusta un modelo OLS de tendencia temporal y proyecta el valor a 2027.

    Estima la relación lineal entre el tiempo y el monto de recaudo. Si la calidad
    del ajuste no alcanza el umbral mínimo (R² < 0.30), se descarta la recta y se
    utiliza el promedio simple de los últimos dos años (2025 y 2026). En cualquier
    caso, el valor proyectado se acota inferiormente en cero para evitar recaudos
    negativos.

    Args:
        year_vals (array-like): Vector numérico con los años observados.
        value_vals (array-like): Vector numérico con los montos de recaudo histórico.

    Returns:
        tuple: Tupla con tres elementos:
            - pred (float): Monto de recaudo proyectado a 2027 (mínimo 0).
            - r2 (float): Coeficiente de determinación R² del ajuste lineal.
            - method (str): Identificador del método aplicado ('ols' o 'avg_last_2').
    """
    X = sm.add_constant(year_vals)
    y = value_vals.astype(float)
    model = sm.OLS(y, X).fit()
    const, slope = model.params[0], model.params[1]
    pred = const + slope * 2027
    r2 = model.rsquared

    if r2 < R2_THRESHOLD:
        # Alternativa cuando R² es menor a 0.30: promedio simple de 2025 y 2026
        recent_mask = np.isin(year_vals, [2025, 2026])
        recent = y[recent_mask]
        if len(recent) >= 2:
            pred = recent.mean()
        elif len(recent) == 1:
            pred = recent.iloc[0]
        return max(0, pred), r2, "avg_last_2"

    return max(0, pred), r2, "ols"


def plot_department(dept: str, historical: pd.DataFrame, col: str,
                    pred_value: float, ylabel: str, r2: float,
                    method: str, output_dir: str):
    """Genera y guarda el gráfico individual de tendencia histórica y proyección.

    Crea una figura que visualiza los datos históricos observados, la línea de
    tendencia estimada y el valor proyectado para 2027, exportándola en formato PNG.

    Args:
        dept: Nombre del departamento evaluado.
        historical: DataFrame que contiene la serie anual ('Year' y columna de valor).
        col: Nombre de la columna que contiene el valor a graficar.
        pred_value: Monto proyectado para el año 2027.
        ylabel: Texto descriptivo para la etiqueta del eje vertical.
        r2: Coeficiente de determinación R² obtenido en el ajuste.
        method: Método utilizado para el cálculo ('ols', 'avg_last_2' o 'last_value').
        output_dir: Directorio base donde se guardará la imagen en la carpeta 'graficos'.

    Returns:
        None
    """
    years = historical["Year"].values
    values = historical[col].values

    fig, ax = plt.subplots(figsize=(8, 4.5))
    ax.scatter(years, values, color="#2c7fb8", s=40, zorder=5, label="Histórico")
    all_years = np.arange(years.min(), 2028)
    coeffs = np.polyfit(years, values, 1)
    line = np.polyval(coeffs, all_years)
    ax.plot(all_years, line, color="#2c7fb8", linewidth=1.5, alpha=0.7, label="Tendencia")
    ax.scatter([2027], [pred_value], color="#d73027", s=80, zorder=6, label="Proyección 2027")

    method_label = {"ols": "OLS", "avg_last_2": "Prom. 2025-2026"}.get(method, method)
    ax.set_xlabel("Año")
    ax.set_ylabel(ylabel)
    ax.set_title(f"{dept} — {ylabel} (R² = {r2:.3f}, {method_label})")
    ax.legend(frameon=True, fancybox=True, shadow=False)
    ax.set_xticks(list(range(int(years.min()), 2028)))
    fig.tight_layout()
    safe_name = dept.replace("/", "-").replace("\\", "-").replace(" ", "_")
    fname = f"{safe_name}_{col.lower()}.png"
    fig.savefig(os.path.join(output_dir, "graficos", fname), dpi=150)
    plt.close(fig)


def run_projection(output_dir: str, skip_plots: bool = False):
    """Ejecuta el proceso completo de proyección de recaudo en origen para 2027.

    Construye la serie histórica consolidada a partir de las hojas de 2021 a 2026,
    ajusta la proyección para frutas, hortalizas y total por cada departamento,
    exporta los resultados a tablas CSV y guarda los gráficos individuales.

    Args:
        output_dir: Carpeta de destino para los archivos CSV y los gráficos.
        skip_plots: Indica si se debe omitir la generación de gráficos PNG para
            acelerar la ejecución.

    Returns:
        tuple[list[dict], list[dict], list[dict]]: Tres listas de diccionarios con
        las proyecciones individuales de frutas, hortalizas y total departamental.
    """
    os.makedirs(output_dir, exist_ok=True)
    graf_dir = os.path.join(output_dir, "graficos")
    if not skip_plots:
        os.makedirs(graf_dir, exist_ok=True)

    print("Construyendo serie histórica 2021-2026 desde Recaudo Origen...")
    all_years = []
    for sheet_name, year in SHEETS.items():
        print(f"  {year}: {sheet_name}...")
        annual = load_origen_year(ORIGEN_FILE, sheet_name)
        annual["Year"] = year
        all_years.append(annual)
        print(f"    -> {len(annual)} departamentos")

    hist = pd.concat(all_years, ignore_index=True)
    print(f"\nTotal observaciones: {len(hist)}")
    print(f"Departamentos únicos: {sorted(hist['Departamento_Limpio'].unique())}")
    print()

    all_depts = sorted(hist["Departamento_Limpio"].unique())

    results_frutas = []
    results_hortalizas = []
    results_total = []

    for dept in all_depts:
        dept_data = hist[hist["Departamento_Limpio"] == dept].sort_values("Year")
        years = dept_data["Year"].values
        n_obs = len(years)

        # Si hay menos de 3 años de historia, no es factible estimar OLS; se usa el último dato conocido
        if n_obs < 3:
            pred_f = dept_data["Recaudo_Frutas"].iloc[-1]
            pred_h = dept_data["Recaudo_Hortalizas"].iloc[-1]
            pred_t = dept_data["Recaudo_Total"].iloc[-1]
            results_frutas.append({"Departamento": dept, "Recaudo_Origen_Frutas_2027": max(0, pred_f), "R2": 0, "Metodo": "last_value"})
            results_hortalizas.append({"Departamento": dept, "Recaudo_Origen_Hortalizas_2027": max(0, pred_h), "R2": 0, "Metodo": "last_value"})
            results_total.append({"Departamento": dept, "Recaudo_Origen_2027": max(0, pred_t), "R2": 0, "Metodo": "last_value"})
            continue

        for col, results_list, label in [
            ("Recaudo_Frutas", results_frutas, "Recaudo_Origen_Frutas_2027"),
            ("Recaudo_Hortalizas", results_hortalizas, "Recaudo_Origen_Hortalizas_2027"),
            ("Recaudo_Total", results_total, "Recaudo_Origen_2027"),
        ]:
            values = dept_data[col].values.astype(float)
            pred, r2, method = fit_ols(years, values)

            results_list.append({
                "Departamento": dept,
                label: round(pred, 2),
                "R2": round(r2, 4),
                "Metodo": method,
            })

            method_label = {"ols": "OLS", "avg_last_2": "Prom. 25-26", "last_value": "Último valor"}.get(method, method)
            print(f"  {dept:35s} {col:25s} -> COP${pred:>14,.2f}  (R²={r2:.3f}) [{method_label}]")

            if not skip_plots:
                plot_department(
                    dept=dept,
                    historical=dept_data,
                    col=col,
                    pred_value=pred,
                    ylabel=label.replace("_", " "),
                    r2=r2,
                    method=method,
                    output_dir=output_dir,
                )

    df_frutas = pd.DataFrame(results_frutas)
    df_frutas.to_csv(os.path.join(output_dir, "proyeccion_origen_frutas.csv"), index=False, encoding="utf-8-sig")
    print(f"\nSaved: proyeccion_origen_frutas.csv ({len(df_frutas)} depts)")

    df_hortalizas = pd.DataFrame(results_hortalizas)
    df_hortalizas.to_csv(os.path.join(output_dir, "proyeccion_origen_hortalizas.csv"), index=False, encoding="utf-8-sig")
    print(f"Saved: proyeccion_origen_hortalizas.csv ({len(df_hortalizas)} depts)")

    df_total = pd.DataFrame(results_total)
    df_total.to_csv(os.path.join(output_dir, "proyeccion_origen_total.csv"), index=False, encoding="utf-8-sig")
    print(f"Saved: proyeccion_origen_total.csv ({len(df_total)} depts)")

    r2_rows = []
    for dept in all_depts:
        for var in ["Recaudo_Origen_Frutas_2027", "Recaudo_Origen_Hortalizas_2027", "Recaudo_Origen_2027"]:
            r2_rows.append({
                "Departamento": dept,
                "Variable": var,
                "R2": None,
                "Metodo": None,
            })

    # Asignar los valores de R² y método calculados para cada variable
    for lst, var in [(results_frutas, "Recaudo_Origen_Frutas_2027"),
                     (results_hortalizas, "Recaudo_Origen_Hortalizas_2027"),
                     (results_total, "Recaudo_Origen_2027")]:
        for row in lst:
            for r2_row in r2_rows:
                if r2_row["Departamento"] == row["Departamento"] and r2_row["Variable"] == var:
                    r2_row["R2"] = row["R2"]
                    r2_row["Metodo"] = row["Metodo"]
    r2_df = pd.DataFrame(r2_rows)
    r2_df.to_csv(os.path.join(output_dir, "reporte_r2_origen.csv"), index=False, encoding="utf-8-sig")
    print(f"Saved: reporte_r2_origen.csv")

    print(f"\n{'='*60}")
    print(f"  Total departamentos procesados: {len(all_depts)}")
    print(f"  Output: {output_dir}")
    print(f"{'='*60}")
    return results_frutas, results_hortalizas, results_total


def main():
    """Ejecuta el script de proyección desde consola leyendo los argumentos del usuario."""
    parser = argparse.ArgumentParser(
        description="Proyectar Recaudo Origen por departamento a 2027"
    )
    parser.add_argument(
        "--output-dir",
        default=DEFAULT_OUTPUT,
        help=f"Output directory (default: {DEFAULT_OUTPUT})",
    )
    parser.add_argument(
        "--skip-plots",
        action="store_true",
        help="Skip generating per-department plots",
    )
    args = parser.parse_args()
    run_projection(args.output_dir, skip_plots=args.skip_plots)


if __name__ == "__main__":
    main()
