"""
Genera el desglose por departamento de la asignacion final 2027.

Fuente:
  - data/results/05_asignacion_final.csv: asignacion oficial del pipeline
    (escenario 'completos', generada por scripts/generar_entregable_final.py).
    No se usa la variante _C7 (escenario de indices), que vive en paralelo.

Salida:
  - results/desglose_asignacion_2027.xlsx: hoja 'Desglose' con una fila por
    departamento (27, ordenadas por Share_Final descendente) y las columnas
    Departamento, Recaudo_2027, VND_Base_Piso, Piso_Legal_50, Fito_Asignado,
    Proyectos_Asignado, PNFH_Piso, PNFH_Equidad, PNFH_Fomento, PNFH_Total,
    Total_Recibido, Share_Final y Cumple_Piso. Sin fila de totales: exactamente
    la estructura del archivo original (commit c4a7c82), ahora reproducible.

VND_Base_Piso (valor neto disponible, base sobre la que se calcula el piso
legal del 50% - Art. 8 Ley 118/1994) no viene como columna en el CSV 05: se
reconstruye como 2 * Piso_Legal_50, porque el piso legal es el 50% del VND.
El CSV almacena el piso redondeado al peso, por lo que el VND reconstruido
puede diferir del calculo interno de la cascada en menos de 1 COP por fila
(diferencia de redondeo, no de datos).

Verificaciones fail-closed (no se escribe nada si fallan):
  - columnas requeridas presentes y universo de 27 departamentos unicos;
  - PNFH_Total = PNFH_Piso + PNFH_Equidad + PNFH_Fomento (por fila);
  - Total_Recibido = Fito_Asignado + Proyectos_Asignado + PNFH_Total
    + Otros_Alianzas (por fila y en el total nacional);
  - Share_Final suma exactamente 1.

Uso (desde la raiz del repositorio):
    python scripts/generar_desglose_asignacion.py
"""

import sys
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
RUTA_ENTRADA = BASE / "data" / "results" / "05_asignacion_final.csv"
RUTA_SALIDA = BASE / "results" / "desglose_asignacion_2027.xlsx"

DEPTOS_ESPERADOS = N_DEPTOS_MODELO
TOLERANCIA_COP = 1.0    # COP: absorbe redondeos del CSV al peso
TOLERANCIA_SHARE = 1e-9

# Columnas del desglose, en el orden exacto del archivo original.
COLUMNAS = [
    "Departamento",
    "Recaudo_2027",
    "VND_Base_Piso",
    "Piso_Legal_50",
    "Fito_Asignado",
    "Proyectos_Asignado",
    "PNFH_Piso",
    "PNFH_Equidad",
    "PNFH_Fomento",
    "PNFH_Total",
    "Total_Recibido",
    "Share_Final",
    "Cumple_Piso",
]

# Columnas del CSV 05 que alimentan el desglose (mas Otros_Alianzas, que solo
# se usa para verificar el cierre de la bolsa).
COLUMNAS_REQUERIDAS = [
    "Departamento",
    "Recaudo_2027",
    "Piso_Legal_50",
    "Fito_Asignado",
    "Proyectos_Asignado",
    "PNFH_Piso",
    "PNFH_Equidad",
    "PNFH_Fomento",
    "PNFH_Total",
    "Total_Recibido",
    "Share_Final",
    "Cumple_Piso",
    "Otros_Alianzas",
]


def money(x):
    return f"${x:,.0f}" if pd.notna(x) else ""


def cargar_asignacion():
    """Carga el CSV 05 y valida archivo, columnas y universo (fail-closed)."""
    if not RUTA_ENTRADA.exists():
        raise FileNotFoundError(
            f"No existe {RUTA_ENTRADA}: ejecute primero el pipeline "
            f"(scripts/generar_entregable_final.py) para producir la "
            f"asignacion final."
        )
    df = pd.read_csv(RUTA_ENTRADA, encoding="utf-8-sig")
    faltan = [c for c in COLUMNAS_REQUERIDAS if c not in df.columns]
    if faltan:
        raise ValueError(
            f"{RUTA_ENTRADA} no contiene las columnas requeridas {faltan}; "
            f"columnas presentes: {list(df.columns)}"
        )
    if df["Departamento"].isna().any() or df["Departamento"].duplicated().any():
        raise ValueError(
            f"{RUTA_ENTRADA}: Departamentos con nulos o duplicados "
            f"({df['Departamento'].tolist()})"
        )
    if len(df) != DEPTOS_ESPERADOS:
        raise ValueError(
            f"{RUTA_ENTRADA}: se esperaban {DEPTOS_ESPERADOS} departamentos, "
            f"hay {len(df)}"
        )
    return df


def construir_desglose(asignacion):
    """Construye el desglose ordenado por Share_Final descendente.

    VND_Base_Piso = 2 * Piso_Legal_50 (el piso legal es el 50% del valor neto
    disponible; ver docstring del modulo). Las columnas con valores enteros
    se escriben como enteros, igual que en el archivo original.
    """
    desglose = asignacion[COLUMNAS_REQUERIDAS[:-1]].copy()  # sin Otros_Alianzas
    desglose["VND_Base_Piso"] = 2.0 * desglose["Piso_Legal_50"]
    desglose = desglose[COLUMNAS]

    for col in ("Recaudo_2027", "Piso_Legal_50", "PNFH_Fomento",
                "Proyectos_Asignado"):
        serie = desglose[col]
        if pd.api.types.is_numeric_dtype(serie) and (serie == serie.round()).all():
            desglose[col] = serie.astype("int64")

    desglose = desglose.sort_values(
        "Share_Final", ascending=False, kind="mergesort"
    ).reset_index(drop=True)
    return desglose


def verificar(desglose, asignacion):
    """Checks fail-closed del desglose. Devuelve filas (Check, Valor, OK)."""
    filas = []

    n = len(desglose)
    filas.append(
        (f"Departamentos = {DEPTOS_ESPERADOS}", str(n), n == DEPTOS_ESPERADOS)
    )

    dif_pnfh = (
        desglose["PNFH_Total"]
        - (desglose["PNFH_Piso"] + desglose["PNFH_Equidad"]
           + desglose["PNFH_Fomento"])
    ).abs().max()
    filas.append((
        "PNFH_Total = Piso + Equidad + Fomento (max |dif| COP)",
        f"{dif_pnfh:.3e}",
        dif_pnfh <= TOLERANCIA_COP,
    ))

    componentes = (
        asignacion["Fito_Asignado"] + asignacion["Proyectos_Asignado"]
        + asignacion["PNFH_Total"] + asignacion["Otros_Alianzas"]
    )
    dif_total = (asignacion["Total_Recibido"] - componentes).abs().max()
    filas.append((
        "Total_Recibido = Fito + Proyectos + PNFH + Otros (max |dif| COP)",
        f"{dif_total:.3e}",
        dif_total <= TOLERANCIA_COP,
    ))

    suma_nacional = abs(
        asignacion["Total_Recibido"].sum() - componentes.sum()
    )
    filas.append((
        "Cierre nacional de la bolsa (dif COP)",
        f"{suma_nacional:.3e}",
        suma_nacional <= TOLERANCIA_COP,
    ))

    suma_share = desglose["Share_Final"].sum()
    filas.append((
        "Suma Share_Final = 1",
        f"{suma_share:.12f}",
        abs(suma_share - 1.0) <= TOLERANCIA_SHARE,
    ))

    ordenado = desglose["Share_Final"].is_monotonic_decreasing
    filas.append((
        "Orden por Share_Final descendente",
        str(ordenado),
        bool(ordenado),
    ))
    return filas


def main():
    print("=" * 78)
    print(" DESGLOSE DE LA ASIGNACION FINAL 2027 ")
    print("=" * 78)

    print(f"[Desglose] Leyendo asignacion: {RUTA_ENTRADA}")
    asignacion = cargar_asignacion()
    bolsa = asignacion["Total_Recibido"].sum()
    print(f"    {len(asignacion)} departamentos; bolsa 2027 = {money(bolsa)}")

    desglose = construir_desglose(asignacion)

    checks = verificar(desglose, asignacion)
    print()
    for nombre, valor, ok in checks:
        print(f"  {'OK   ' if ok else 'FALLO'} {nombre}: {valor}")
    if not all(ok for _, _, ok in checks):
        for nombre, valor, ok in checks:
            if not ok:
                print(f"[FALLO] {nombre}: {valor}")
        raise ValueError(
            "La verificacion fallo (fail-closed): el CSV 05 no cierra las "
            "identidades de la asignacion; no se escribe ningun archivo."
        )

    RUTA_SALIDA.parent.mkdir(parents=True, exist_ok=True)
    try:
        with pd.ExcelWriter(RUTA_SALIDA, engine="openpyxl") as writer:
            desglose.to_excel(writer, sheet_name="Desglose", index=False)
    except PermissionError:
        raise RuntimeError(
            f"No se pudo escribir {RUTA_SALIDA} (archivo abierto en Excel). "
            f"Cierrelo y vuelva a ejecutar."
        )

    print(f"\n[OK] Desglose escrito: {RUTA_SALIDA}")
    print(f"    Hoja 'Desglose': {len(desglose)} filas, {len(COLUMNAS)} columnas")

    print("\nTop 3 departamentos por Total_Recibido:")
    top = desglose.nlargest(3, "Total_Recibido")
    for _, fila in top.iterrows():
        print(
            f"  {fila['Departamento']:<20s} {money(fila['Total_Recibido']):>18s}"
            f"  (share {fila['Share_Final']:.4%})"
        )

    choco = desglose[desglose["Departamento"].str.upper().str.contains(
        "CHOC", na=False)]
    if not choco.empty:
        fila = choco.iloc[0]
        print("\nCHOCO (caso vigilado):")
        print(f"  Recaudo_2027   = {money(fila['Recaudo_2027'])}")
        print(f"  Piso_Legal_50  = {money(fila['Piso_Legal_50'])}")
        print(f"  PNFH_Total     = {money(fila['PNFH_Total'])}")
        print(f"  Total_Recibido = {money(fila['Total_Recibido'])}")

    print("\n" + "=" * 78)
    print(" DESGLOSE COMPLETADO OK ")
    print("=" * 78)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
