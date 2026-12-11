#!/usr/bin/env python
"""
Ejecutor de la suite de pruebas automatizadas del Modelo de Reinversion.

Ejecuta todas las pruebas unitarias e invariantes matematicos/legales:
    python scripts/run_tests.py
"""

import sys
import unittest
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parents[1]
TESTS_DIR = ROOT_DIR / "tests"


def main():
    loader = unittest.TestLoader()
    suite = loader.discover(start_dir=str(TESTS_DIR), pattern="test_*.py")
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    sys.exit(0 if result.wasSuccessful() else 1)


if __name__ == "__main__":
    main()
