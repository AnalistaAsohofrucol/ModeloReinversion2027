"""
Test Suite: Integridad del Pipeline y Portabilidad
Valida la presencia de artefactos de salida y la ausencia total de rutas
fijas (hardcoded drive letters o paths de usuario) en scripts y modulos fuente.
"""

import re
import unittest
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))
from conftest import ROOT_DIR


class TestIntegridadPipeline(unittest.TestCase):
    def test_archivos_entregables_existentes(self):
        """
        SPEC-STR-02: Los artefactos clave de entrega deben existir y tener tamano no nulo.
        """
        archivos_requeridos = [
            ROOT_DIR / "data" / "results" / "05_asignacion_final.csv",
            ROOT_DIR / "data" / "results" / "05_asignacion_final.xlsx",
            ROOT_DIR / "data" / "results" / "07_validacion_modelo.csv",
            ROOT_DIR / "data" / "processed" / "dataset_share.csv",
            ROOT_DIR / "data" / "processed" / "ml_dataset_features.csv",
        ]
        faltantes = []
        for p in archivos_requeridos:
            if not p.exists() or p.stat().st_size == 0:
                faltantes.append(str(p.relative_to(ROOT_DIR)))

        self.assertEqual(len(faltantes), 0, f"Faltan artefactos requeridos o estan vacios: {faltantes}")

    def test_ausencia_rutas_hardcoded(self):
        """
        SPEC-STR-01: Ningun archivo de codigo en src/ o scripts/ puede contener
        rutas absolutas rigidas (ej. D:/, C:/, /home/usuario, C:\\).
        """
        carpetas_codigo = [ROOT_DIR / "src", ROOT_DIR / "scripts"]
        patron_ruta_fija = re.compile(r"['\"][A-Za-z]:[/\\]|['\"]/home/[a-zA-Z0-9_-]+/[^'\"]*['\"]")

        violaciones = []
        for carpeta in carpetas_codigo:
            for archivo_py in carpeta.glob("*.py"):
                # Leer codigo fuente sin ejecutar
                contenido = archivo_py.read_text(encoding="utf-8", errors="ignore")
                for num_linea, linea in enumerate(contenido.splitlines(), start=1):
                    # Omitir comentarios explicativos que mencionan rutas de ejemplo
                    linea_clean = linea.strip()
                    if linea_clean.startswith("#"):
                        continue
                    if patron_ruta_fija.search(linea):
                        violaciones.append(f"{archivo_py.name}:{num_linea} -> {linea_clean}")

        self.assertEqual(
            len(violaciones),
            0,
            f"Se encontraron rutas absolutas fijas en el codigo:\n" + "\n".join(violaciones),
        )


if __name__ == "__main__":
    unittest.main()
