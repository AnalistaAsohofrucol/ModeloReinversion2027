#!/usr/bin/env python
r"""
Lanzador de scripts del modelo con lectura de Excel tolerante a archivos abiertos.

    python scripts/_lanzar.py <script.py> [argumentos...]

Activa src/excel_seguro.instalar() y ejecuta el script como si se hubiera
llamado directamente (mismo __file__, mismo sys.argv). paso.py y
ejecutar_todo.py lanzan cada paso con este archivo.
"""
import runpy
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from src.excel_seguro import instalar  # noqa: E402

if len(sys.argv) < 2:
    sys.exit("Uso: python scripts/_lanzar.py <script.py> [argumentos...]")

instalar()
objetivo = Path(sys.argv[1]).resolve()
sys.argv = [str(objetivo), *sys.argv[2:]]
sys.path.insert(0, str(objetivo.parent))
runpy.run_path(str(objetivo), run_name="__main__")
