"""
Test Suite: Invariantes de Datos y Machine Learning
Valida la integridad de los datasets, el cierre a 1.0 de los shares y la consistencia
estadistica entre los modelos Ridge y Random Forest.
"""

import math
import unittest
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parent))
from conftest import (
    NUM_DEPARTAMENTOS,
    PATH_ASIGNACION_FINAL,
    PATH_DATASET_SHARE,
    load_csv_as_dicts,
)


def pearson_correlation(x, y):
    """Calcula el coeficiente de correlacion de Pearson con libreria estandar."""
    n = len(x)
    if n != len(y) or n == 0:
        return 0.0
    mean_x = sum(x) / n
    mean_y = sum(y) / n
    diff_x = [val - mean_x for val in x]
    diff_y = [val - mean_y for val in y]
    num = sum(dx * dy for dx, dy in zip(diff_x, diff_y))
    den_x = math.sqrt(sum(dx**2 for dx in diff_x))
    den_y = math.sqrt(sum(dy**2 for dy in diff_y))
    if den_x == 0 or den_y == 0:
        return 0.0
    return num / (den_x * den_y)


class TestInvariantesDatos(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.rows_asignacion = load_csv_as_dicts(PATH_ASIGNACION_FINAL)
        cls.rows_share = load_csv_as_dicts(PATH_DATASET_SHARE)

    def test_completitud_27_departamentos(self):
        """
        SPEC-DAT-01: El dataset y los resultados deben tener exactamente los 27
        departamentos oficiales, sin duplicados ni campos vacios en variables clave.
        """
        self.assertEqual(
            len(self.rows_asignacion),
            NUM_DEPARTAMENTOS,
            f"05_asignacion_final tiene {len(self.rows_asignacion)} filas, se esperaban {NUM_DEPARTAMENTOS}",
        )
        self.assertEqual(
            len(self.rows_share),
            NUM_DEPARTAMENTOS,
            f"dataset_share tiene {len(self.rows_share)} filas, se esperaban {NUM_DEPARTAMENTOS}",
        )

        deptos_asig = {r["Departamento"].strip() for r in self.rows_asignacion}
        deptos_share = {r["Departamento"].strip() for r in self.rows_share}

        self.assertEqual(
            len(deptos_asig),
            NUM_DEPARTAMENTOS,
            "Hay departamentos duplicados en 05_asignacion_final",
        )
        self.assertEqual(
            deptos_asig,
            deptos_share,
            "Discrepancia entre departamentos de 05_asignacion_final y dataset_share",
        )

    def test_conservacion_participaciones_shares(self):
        """
        SPEC-DAT-02: Las participaciones relativas (shares) deben sumar exactamente 1.0 (±1e-5).
        """
        suma_target_share = sum(float(r["target_share"]) for r in self.rows_share)
        suma_share_real = sum(float(r["share_real"]) for r in self.rows_share)
        suma_share_prod = sum(float(r["share_productores"]) for r in self.rows_share)

        self.assertAlmostEqual(
            suma_target_share,
            1.0,
            places=5,
            msg=f"target_share suma {suma_target_share}, debe sumar 1.0",
        )
        self.assertAlmostEqual(
            suma_share_real,
            1.0,
            places=5,
            msg=f"share_real suma {suma_share_real}, debe sumar 1.0",
        )
        self.assertAlmostEqual(
            suma_share_prod,
            1.0,
            places=5,
            msg=f"share_productores suma {suma_share_prod}, debe sumar 1.0",
        )

    def test_consistencia_modelos_ridge_rf(self):
        """
        SPEC-DAT-03: Las asignaciones de Ridge y Random Forest deben ser positivas
        y correlacionar fuertemente (Pearson > 0.85), demostrando acuerdo estadistico.
        """
        asignaciones_ridge = [float(r["Asignacion_Ridge"]) for r in self.rows_asignacion]
        asignaciones_rf = [float(r["Asignacion_RF"]) for r in self.rows_asignacion]

        self.assertTrue(all(v > 0 for v in asignaciones_ridge), "Hay valores no positivos en Asignacion_Ridge")
        self.assertTrue(all(v > 0 for v in asignaciones_rf), "Hay valores no positivos en Asignacion_RF")

        r = pearson_correlation(asignaciones_ridge, asignaciones_rf)
        self.assertGreater(
            r,
            0.85,
            f"La correlacion entre Ridge y RF ({r:.4f}) es menor al umbral minimo esperado (0.85)",
        )


if __name__ == "__main__":
    unittest.main()
