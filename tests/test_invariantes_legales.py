"""
Test Suite: Invariantes Legales y Financieros
Valida el cumplimiento del Art. 8 de la Ley 118 de 1994, la conservacion
de la masa monetaria y la no negatividad presupuestal.
"""

import unittest
from pathlib import Path
import sys

# Ensure tests root is in sys.path
sys.path.insert(0, str(Path(__file__).resolve().parent))
from conftest import BOLSA_2027, PATH_ASIGNACION_FINAL, load_csv_as_dicts


class TestInvariantesLegales(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.rows = load_csv_as_dicts(PATH_ASIGNACION_FINAL)

    def test_conservacion_masa_monetaria(self):
        """
        SPEC-LEG-01: La suma asignada a los departamentos debe coincidir
        con la bolsa neta oficial ($45.235.957.632) con residuo < $1 COP.
        """
        total_recibido = sum(float(r["Total_Recibido"]) for r in self.rows)
        diferencia = abs(total_recibido - BOLSA_2027)
        self.assertLess(
            diferencia,
            1.0,
            f"La suma de Total_Recibido (${total_recibido:,.2f}) difiere de BOLSA_2027 (${BOLSA_2027:,.2f}) por ${diferencia:.2f}",
        )

        monto_final = sum(float(r["Monto_Final"]) for r in self.rows)
        diferencia_mf = abs(monto_final - BOLSA_2027)
        self.assertLess(
            diferencia_mf,
            1.0,
            f"La suma de Monto_Final (${monto_final:,.2f}) difiere de BOLSA_2027 (${BOLSA_2027:,.2f}) por ${diferencia_mf:.2f}",
        )

    def test_cumplimiento_piso_legal_50(self):
        """
        SPEC-LEG-02: Ningun departamento puede recibir menos del 50% de su
        recaudo corregido por Grandes Superficies (Art. 8, Ley 118 de 1994).
        """
        departamentos_incumplen = []
        for r in self.rows:
            depto = r["Departamento"]
            total = float(r["Total_Recibido"])
            piso = float(r["Piso_Legal_50"])
            # Tolerancia de $0.05 por redondeo de punto flotante
            if total < piso - 0.05:
                departamentos_incumplen.append((depto, total, piso))

        self.assertEqual(
            len(departamentos_incumplen),
            0,
            f"Departamentos que no cumplen el piso legal 50%: {departamentos_incumplen}",
        )

    def test_no_negatividad(self):
        """
        SPEC-LEG-03: Ningun rubro presupuestal puede ser negativo en ningun departamento.
        """
        columnas_monetarias = [
            "Monto_Final",
            "Total_Recibido",
            "Fito_Asignado",
            "Proyectos_Asignado",
            "PNFH_Piso",
            "PNFH_Equidad",
            "PNFH_Fomento",
            "PNFH_Total",
            "Total_Recibido_Frutas",
            "Total_Recibido_Hortalizas",
        ]
        errores_negativos = []
        for r in self.rows:
            depto = r["Departamento"]
            for col in columnas_monetarias:
                valor = float(r[col])
                if valor < 0.0:
                    errores_negativos.append((depto, col, valor))

        self.assertEqual(
            len(errores_negativos),
            0,
            f"Se encontraron rubros negativos: {errores_negativos}",
        )

    def test_consistencia_cascada_presupuestal(self):
        """
        SPEC-LEG-04: La cascada debe cerrar exactamente en cada departamento:
        Total = Fito + Proyectos + PNFH_Total
        PNFH_Total = PNFH_Piso + PNFH_Equidad + PNFH_Fomento
        Total = Frutas + Hortalizas
        """
        for r in self.rows:
            depto = r["Departamento"]
            total = float(r["Total_Recibido"])
            fito = float(r["Fito_Asignado"])
            proy = float(r["Proyectos_Asignado"])
            pnfh_tot = float(r["PNFH_Total"])
            pnfh_piso = float(r["PNFH_Piso"])
            pnfh_eq = float(r["PNFH_Equidad"])
            pnfh_fom = float(r["PNFH_Fomento"])
            frutas = float(r["Total_Recibido_Frutas"])
            hortalizas = float(r["Total_Recibido_Hortalizas"])

            # 1. Total = Fito + Proyectos + PNFH
            suma_rubros = fito + proy + pnfh_tot
            self.assertAlmostEqual(
                total,
                suma_rubros,
                delta=0.05,
                msg=f"Inconsistencia Fito+Proy+PNFH en {depto}: {total} vs {suma_rubros}",
            )

            # 2. PNFH_Total = Piso + Equidad + Fomento
            suma_pnfh = pnfh_piso + pnfh_eq + pnfh_fom
            self.assertAlmostEqual(
                pnfh_tot,
                suma_pnfh,
                delta=0.05,
                msg=f"Inconsistencia interna PNFH en {depto}: {pnfh_tot} vs {suma_pnfh}",
            )

            # 3. Total = Frutas + Hortalizas
            suma_lineas = frutas + hortalizas
            self.assertAlmostEqual(
                total,
                suma_lineas,
                delta=0.05,
                msg=f"Inconsistencia Frutas+Hortalizas en {depto}: {total} vs {suma_lineas}",
            )


if __name__ == "__main__":
    unittest.main()
