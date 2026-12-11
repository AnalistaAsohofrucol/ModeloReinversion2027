"""Consolida y actualiza los costos fitosanitarios departamentales en los parametros del modelo.

Este modulo extrae la inversion fitosanitaria por departamento desde los registros
fuente del ICA y SIPSA (distribuidos en bloques por producto o plaga: HLB, Aguacate,
Platano y Berries), unifica las subregiones al departamento correspondiente y actualiza
la hoja 'Fitosanitario_2027' junto con la celda de control presupuestal en el archivo
'Data_Parametros_2027.xlsx'.

Flujo general:
    1. Lee las sub-tablas de distribucion por componente en el archivo Excel fuente.
    2. Consolida los valores por departamento, sumando subregiones (ej. Antioquia Uraba/Suroeste).
    3. Reemplaza los datos en la hoja 'Fitosanitario_2027' y reajusta el rango de la tabla de Excel.
    4. Sincroniza la celda de validacion global en la hoja 'Control' con la inversion total.

Para reutilizar este script con un nuevo archivo fuente, modifique unicamente las constantes
definidas en la seccion CONFIG.
"""

import openpyxl
from collections import defaultdict
from pathlib import Path

# ---------------------------------------------------------
# CONFIG -- parametros editables al cambiar archivos fuente
# ---------------------------------------------------------
DATA_DIR = Path(__file__).parent.parent / "data"

SOURCE_FILE  = DATA_DIR / "Costos por componente Fito 2027 NP2.xlsx"
SOURCE_SHEET = "Costos por componente"

DEST_FILE          = DATA_DIR / "Data_Parametros_2027.xlsx"
DEST_SHEET_FITO    = "Fitosanitario_2027"
DEST_SHEET_CONTROL = "Control"
CONTROL_FITO_CELL  = "B5"  # Celda con el valor consolidado en la hoja Control

# Columnas dentro de cada sub-tabla de distribucion departamental
DEPT_COL  = 2  # Columna B: nombre del departamento
VALUE_COL = 4  # Columna D: valor de inversion

# Rangos de filas con datos para cada bloque (inicio, fin), excluyendo encabezado y total
DISTRIBUTION_BLOCKS = {
    "HLB":      (11, 17),
    "Aguacate": (21, 25),
    "Platano":  (29, 42),
    "Berries":  (46, 49),
}

# Homogenizacion de nombres para consolidar subregiones en un unico departamento
DEPT_ALIASES = {
    "antioquia (suroeste)": "Antioquia",
    "antioquia (uraba)":    "Antioquia",
    "antioquia (urab\u00e1)": "Antioquia",
}

# ---------------------------------------------------------
# Funciones
# ---------------------------------------------------------

def normalize_dept(name: str) -> str:
    """Estandariza el nombre de un departamento y unifica subregiones.

    Elimina espacios en blanco alrededor del texto y mapea subregiones conocidas
    (como 'Antioquia (Suroeste)' o 'Antioquia (Uraba)') a su departamento principal.

    Args:
        name (str): Nombre del departamento o subregion leido del archivo fuente.

    Returns:
        str: Nombre departamental normalizado y consolidado.
    """
    cleaned = name.strip()
    alias = DEPT_ALIASES.get(cleaned.lower())
    return alias if alias else cleaned


def read_source(filepath: Path, sheet_name: str) -> dict:
    """Extrae y consolida los costos de inversion fitosanitaria desde el archivo fuente.

    Recorre los bloques de distribucion departamental definidos en el archivo Excel
    del ICA/SIPSA (HLB, Aguacate, Platano y Berries), acumula los montos por departamento
    aplicando la normalizacion de nombres y devuelve el total consolidado.

    Args:
        filepath (Path): Ruta al archivo Excel fuente con los costos fitosanitarios por componente.
        sheet_name (str): Nombre de la hoja que contiene los bloques de distribucion departamental.

    Returns:
        dict: Diccionario que asocia cada departamento con su valor total de inversion fitosanitaria.
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb[sheet_name]

    totals = defaultdict(float)

    for component, (row_start, row_end) in DISTRIBUTION_BLOCKS.items():
        print(f"  Leyendo bloque: {component} (filas {row_start}-{row_end})")
        for row_idx in range(row_start, row_end + 1):
            dept_cell  = ws.cell(row=row_idx, column=DEPT_COL).value
            value_cell = ws.cell(row=row_idx, column=VALUE_COL).value

            if dept_cell is None or value_cell is None:
                continue

            dept  = normalize_dept(str(dept_cell))
            value = float(value_cell)
            totals[dept] += value
            print(f"    {dept:<35} += {value:>22,.2f}")

    return dict(totals)


def update_dest(filepath: Path, fito_sheet: str, control_sheet: str,
                control_cell: str, dept_totals: dict) -> None:
    """Actualiza la hoja fitosanitaria y la celda de control en el archivo de parametros.

    Sobrescribe el contenido de la tabla en la hoja fitosanitaria con los valores
    departamentales ordenados alfabeticamente, restaura la formula de totalizacion,
    actualiza el rango de la tabla de Excel para excluir la fila de total y registra
    el gran total nacional en la celda de control presupuestal correspondiente.

    Args:
        filepath (Path): Ruta al libro Excel de parametros del modelo (Data_Parametros_2027.xlsx).
        fito_sheet (str): Nombre de la hoja donde se escribe el detalle fitosanitario ('Fitosanitario_2027').
        control_sheet (str): Nombre de la hoja de control de totales ('Control').
        control_cell (str): Referencia de la celda donde se registra el consolidado global (ej. 'B5').
        dept_totals (dict): Diccionario con el valor total de inversion por departamento.

    Returns:
        None
    """
    wb = openpyxl.load_workbook(filepath)
    ws_fito    = wb[fito_sheet]
    ws_control = wb[control_sheet]

    # Detectar el nombre de la tabla de Excel para reajustar su rango al final
    table_name = None
    for tbl in ws_fito.tables.values():
        table_name = tbl.name
        break

    # Limpiar filas previas manteniendo la fila de encabezado intacta
    header_row = 1
    last_row   = ws_fito.max_row
    for row in ws_fito.iter_rows(min_row=header_row + 1, max_row=last_row):
        for cell in row:
            cell.value = None

    sorted_depts = sorted(dept_totals.items(), key=lambda x: x[0])
    grand_total  = sum(dept_totals.values())

    write_row = header_row + 1
    for dept, value in sorted_depts:
        ws_fito.cell(row=write_row, column=1).value = dept
        ws_fito.cell(row=write_row, column=2).value = value
        write_row += 1

    # Conservar la formula original de la fila Total (ej. SUBTOTAL) o usar SUM por defecto
    total_row = write_row
    ws_fito.cell(row=total_row, column=1).value = "Total"

    existing_formula = ws_fito.cell(row=last_row, column=2).value
    if existing_formula and str(existing_formula).startswith("="):
        ws_fito.cell(row=total_row, column=2).value = existing_formula
    else:
        ws_fito.cell(row=total_row, column=2).value = (
            f"=SUM(B{header_row + 1}:B{total_row - 1})"
        )

    # Las tablas estructuradas de Excel deben excluir la fila de totales en su rango
    if table_name and table_name in ws_fito.tables:
        new_ref = f"A{header_row}:B{total_row - 1}"
        ws_fito.tables[table_name].ref = new_ref
        print(f"\n  Tabla '{table_name}' actualizada -> ref: {new_ref}")

    ws_control[control_cell] = grand_total
    print(f"  {control_sheet}!{control_cell} -> {grand_total:,.2f}")

    wb.save(filepath)
    print(f"\n  Archivo guardado: {filepath.name}")


# ---------------------------------------------------------
# Main
# ---------------------------------------------------------

def main() -> None:
    """Ejecuta el flujo completo de actualizacion del componente fitosanitario.

    Lee los costos por componente desde el archivo fuente, consolida los montos
    a nivel departamental y actualiza la hoja de parametros y la celda de control.

    Returns:
        None
    """
    print("=" * 65)
    print("Leyendo archivo fuente...")
    print(f"  {SOURCE_FILE.name}\n")
    dept_totals = read_source(SOURCE_FILE, SOURCE_SHEET)

    grand_total = sum(dept_totals.values())
    print(f"\nResumen consolidado ({len(dept_totals)} departamentos):")
    for dept, val in sorted(dept_totals.items()):
        print(f"  {dept:<35} {val:>22,.2f}")
    print(f"  {'TOTAL':<35} {grand_total:>22,.2f}")

    print("\nActualizando archivo destino...")
    print(f"  {DEST_FILE.name}")
    update_dest(
        filepath=DEST_FILE,
        fito_sheet=DEST_SHEET_FITO,
        control_sheet=DEST_SHEET_CONTROL,
        control_cell=CONTROL_FITO_CELL,
        dept_totals=dept_totals,
    )

    print("\nProceso completado exitosamente.")
    print("=" * 65)


if __name__ == "__main__":
    main()
