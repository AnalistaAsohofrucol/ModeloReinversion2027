r"""
Lectura de Excel tolerante a libros abiertos en Microsoft Excel (Windows).

Windows bloquea los .xlsx abiertos en Excel y pandas/openpyxl fallan con
PermissionError al leerlos. `instalar()` envuelve pd.read_excel, pd.ExcelFile y
openpyxl.load_workbook: si el archivo está bloqueado, se copia a una carpeta
temporal y se lee la copia. Solo afecta la LECTURA; los originales nunca se
modifican y la escritura de salidas se comporta igual que antes.

Lo usa scripts/_lanzar.py (paso.py y ejecutar_todo.py lanzan cada script con él).
"""
from __future__ import annotations

import atexit
import shutil
import tempfile
from pathlib import Path

_TMP: Path | None = None


def _copia(ruta) -> Path:
    global _TMP
    if _TMP is None:
        _TMP = Path(tempfile.mkdtemp(prefix="excel_seguro_"))
        atexit.register(shutil.rmtree, _TMP, True)
    origen = Path(ruta)
    destino = _TMP / f"{len(list(_TMP.iterdir()))}_{origen.name}"
    shutil.copy2(origen, destino)
    print(f"    [aviso] {origen.name} está abierto en Excel; se lee una copia temporal (el original no se toca).")
    return destino


def _es_ruta(x) -> bool:
    return isinstance(x, (str, Path)) and str(x).lower().endswith((".xlsx", ".xlsm", ".xls"))


def guardar_seguro(ruta, escribir, espera_seg: int = 120) -> Path:
    """Escribe un libro aunque la versión anterior esté abierta en Excel.

    `escribir(ruta_temporal)` genera el archivo en un temporal de la misma
    carpeta; luego se reemplaza el destino. Si el destino sigue abierto tras
    `espera_seg`, el resultado queda como '<nombre>_nuevo_HHMMSS.xlsx'.
    """
    import os
    import time
    from datetime import datetime

    ruta = Path(ruta)
    tmp = ruta.with_name(f"~tmp_{ruta.name}")
    escribir(tmp)
    t0 = time.time()
    avisado = False
    while True:
        try:
            os.replace(tmp, ruta)
            return ruta
        except PermissionError:
            if not avisado:
                print(f"    >>> {ruta.name} está abierto en Excel. Ciérrelo para actualizarlo "
                      f"(espero hasta {espera_seg // 60} min)...", flush=True)
                avisado = True
            if time.time() - t0 > espera_seg:
                alterna = ruta.with_name(f"{ruta.stem}_nuevo_{datetime.now():%H%M%S}{ruta.suffix}")
                os.replace(tmp, alterna)
                print(f"    >>> Sigue abierto: el resultado quedó en {alterna.name}")
                return alterna
            time.sleep(5)


def instalar() -> None:
    import openpyxl
    import pandas as pd

    if getattr(pd, "_excel_seguro", False):
        return
    read_excel_orig = pd.read_excel
    excelfile_orig = pd.ExcelFile
    load_wb_orig = openpyxl.load_workbook

    def read_excel(io, *args, **kwargs):
        try:
            return read_excel_orig(io, *args, **kwargs)
        except PermissionError:
            if _es_ruta(io):
                return read_excel_orig(_copia(io), *args, **kwargs)
            raise

    class ExcelFile(excelfile_orig):  # type: ignore[misc, valid-type]
        def __init__(self, path_or_buffer, *args, **kwargs):
            try:
                super().__init__(path_or_buffer, *args, **kwargs)
            except PermissionError:
                if _es_ruta(path_or_buffer):
                    super().__init__(_copia(path_or_buffer), *args, **kwargs)
                else:
                    raise

    def load_workbook(filename, *args, **kwargs):
        try:
            return load_wb_orig(filename, *args, **kwargs)
        except PermissionError:
            if _es_ruta(filename):
                return load_wb_orig(_copia(filename), *args, **kwargs)
            raise

    pd.read_excel = read_excel
    pd.ExcelFile = ExcelFile
    openpyxl.load_workbook = load_workbook
    try:
        import openpyxl.reader.excel as _rx
        _rx.load_workbook = load_workbook
    except Exception:  # noqa: BLE001
        pass
    pd._excel_seguro = True
