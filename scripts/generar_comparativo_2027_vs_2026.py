"""Genera el comparativo presupuestal entre 2026 y la propuesta 2027 por departamento.

Compara la asignacion historica real de 2026 frente a la distribucion
optimizada de reinversion para 2027 en los 27 departamentos del modelo,
calculando brechas monetarias absolutas, variaciones porcentuales y cambios
en la participacion relativa (share).

Fuentes de datos:
    - data/results/05_asignacion_final.csv: Resultados consolidados de asignacion 2027.

Archivos generados:
    - results/comparativo_2027_vs_2026_actualizado.xlsx: Reporte tabular en Excel.
    - data/results/evidencia/comparativo_2027_vs_2026.csv: Respaldo tabular en CSV.
"""

import sys
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
from io_utils import safe_excel_writer
RUTA_ENTRADA = ROOT / "data/results/05_asignacion_final.csv"
RUTA_XLSX = ROOT / "results/comparativo_2027_vs_2026_actualizado.xlsx"
RUTA_CSV = ROOT / "data/results/evidencia/comparativo_2027_vs_2026.csv"


def money(x):
    """Convierte un valor numerico a texto con formato monetario.

    Args:
        x (float | int | None): Monto monetario a formatear.

    Returns:
        str: Texto formateado con signo de pesos (ej. '$1,500,000') o cadena
            vacia si el valor es nulo o no numerico.
    """
    return f"${x:,.0f}" if pd.notna(x) else ""


def main():
    """Ejecuta la comparacion presupuestal entre 2026 y 2027 a nivel departamental.

    Lee la asignacion final de 2027, contrasta los montos y participaciones
    frente a la ejecucion real de 2026 para los 27 departamentos del modelo,
    agrega la fila consolidada nacional y exporta las tablas a CSV y Excel.
    Adicionalmente, imprime en consola los departamentos con mayores aumentos
    y disminuciones de presupuesto.

    Returns:
        None
    """
    df = pd.read_csv(RUTA_ENTRADA, encoding="utf-8-sig")

    cols = [
        "Departamento",
        "Inv_Real_2026",
        "Total_Recibido",
        "share_real",
        "Share_Final",
    ]
    comp = df[cols].copy()

    comp = comp.rename(
        columns={
            "Inv_Real_2026": "Inversion_Real_2026",
            "Total_Recibido": "Inversion_Total_2027",
            "share_real": "Share_Real_2026",
            "Share_Final": "Share_2027",
        }
    )

    comp["Diferencia_Abs_2027_vs_2026"] = (
        comp["Inversion_Total_2027"] - comp["Inversion_Real_2026"]
    )

    # Evita division por cero si el departamento no registro inversion en 2026
    comp["Variacion_Pct_Sobre_2026"] = np.where(
        comp["Inversion_Real_2026"] > 0,
        (comp["Diferencia_Abs_2027_vs_2026"] / comp["Inversion_Real_2026"]) * 100,
        np.nan,
    )

    comp["Delta_Share_pp"] = (comp["Share_2027"] - comp["Share_Real_2026"]) * 100

    comp = comp.sort_values("Diferencia_Abs_2027_vs_2026", ascending=False)

    # Consolidado nacional para los 27 departamentos del modelo
    total_row = {
        "Departamento": "TOTAL NACIONAL",
        "Inversion_Real_2026": comp["Inversion_Real_2026"].sum(),
        "Inversion_Total_2027": comp["Inversion_Total_2027"].sum(),
        "Share_Real_2026": comp["Share_Real_2026"].sum(),
        "Share_2027": comp["Share_2027"].sum(),
        "Diferencia_Abs_2027_vs_2026": comp["Diferencia_Abs_2027_vs_2026"].sum(),
        "Variacion_Pct_Sobre_2026": (
            (comp["Inversion_Total_2027"].sum() - comp["Inversion_Real_2026"].sum())
            / comp["Inversion_Real_2026"].sum()
            * 100
        ),
        "Delta_Share_pp": (comp["Share_2027"].sum() - comp["Share_Real_2026"].sum()) * 100,
    }
    comp = pd.concat([comp, pd.DataFrame([total_row])], ignore_index=True)

    RUTA_CSV.parent.mkdir(parents=True, exist_ok=True)
    comp.to_csv(RUTA_CSV, index=False, encoding="utf-8-sig")

    RUTA_XLSX.parent.mkdir(parents=True, exist_ok=True)
    with safe_excel_writer(RUTA_XLSX) as writer:
        comp.to_excel(writer, sheet_name="Comparativo_2027_vs_2026", index=False)

    print("=== COMPARATIVO 2027 vs 2026 ===\n")
    print(f"Total 2026: {money(comp['Inversion_Real_2026'].iloc[-1])}")
    print(f"Total 2027: {money(comp['Inversion_Total_2027'].iloc[-1])}")
    print(
        f"Variacion nacional: {comp['Variacion_Pct_Sobre_2026'].iloc[-1]:+.2f}%\n"
    )

    display = comp.iloc[:-1][[
        "Departamento",
        "Inversion_Real_2026",
        "Inversion_Total_2027",
        "Diferencia_Abs_2027_vs_2026",
        "Variacion_Pct_Sobre_2026",
        "Delta_Share_pp",
    ]].copy()
    display["Inversion_Real_2026"] = display["Inversion_Real_2026"].apply(money)
    display["Inversion_Total_2027"] = display["Inversion_Total_2027"].apply(money)
    display["Diferencia_Abs_2027_vs_2026"] = display["Diferencia_Abs_2027_vs_2026"].apply(
        lambda x: f"${x:+,.0f}"
    )
    display["Variacion_Pct_Sobre_2026"] = display["Variacion_Pct_Sobre_2026"].apply(
        lambda x: f"{x:+.2f}%" if pd.notna(x) else "n/a"
    )
    display["Delta_Share_pp"] = display["Delta_Share_pp"].apply(lambda x: f"{x:+.2f} pp")

    print("Top 10 ganadores:")
    print(display.head(10).to_string(index=False))
    print("\nTop 10 perdedores:")
    print(display.tail(10).to_string(index=False))

    print(f"\nArchivos generados:")
    print(f"  - {RUTA_XLSX}")
    print(f"  - {RUTA_CSV}")


if __name__ == "__main__":
    main()
