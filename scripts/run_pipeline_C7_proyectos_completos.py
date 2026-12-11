#!/usr/bin/env python
"""
Wrapper del pipeline oficial C7 con proyectos completos.

Formula todos los proyectos de la hoja Proyectos_2027:
  - Analdex, Cebolla, Risaralda Industria, Reservorios, ACIA,
    Arándanos, Promigas.

Total proyectos: $3.303.135.666
PNFH remanente: $33.744.433.153

Conserva la poda del Random Forest (min_samples_leaf=5, max_depth=5).
"""

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def main() -> int:
    cmd = [
        sys.executable,
        str(ROOT / "scripts" / "run_pipeline.py"),
        "--escenario", "C7",
    ]
    return subprocess.run(cmd, cwd=str(ROOT)).returncode


if __name__ == "__main__":
    raise SystemExit(main())
