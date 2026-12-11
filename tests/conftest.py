"""
Shared configuration, paths, and fixtures for the test suite.
Designed for dual-runner execution: unittest and pytest.
"""

import csv
import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT_DIR / "src"))

# Canonical financial constants
from config import BOLSA_2027  # noqa: E402  (leída de Param_Func; ya no escrita a mano)
from config import N_DEPTOS_MODELO  # noqa: E402
NUM_DEPARTAMENTOS = N_DEPTOS_MODELO

# Canonical file paths
PATH_ASIGNACION_FINAL = ROOT_DIR / "data" / "results" / "05_asignacion_final.csv"
PATH_DATASET_SHARE = ROOT_DIR / "data" / "processed" / "dataset_share.csv"
PATH_VALIDACION = ROOT_DIR / "data" / "results" / "07_validacion_modelo.csv"


def load_csv_as_dicts(file_path: Path):
    """
    Reads a CSV file into a list of dicts using standard library only.
    Handles utf-8-sig (BOM) properly.
    """
    if not file_path.exists():
        raise FileNotFoundError(f"Required test artifact not found: {file_path}")

    with open(file_path, mode="r", encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        return list(reader)
