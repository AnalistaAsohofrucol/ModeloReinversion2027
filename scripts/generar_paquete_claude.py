#!/usr/bin/env python
r"""
Arma el paquete para guardar el modelo en un proyecto de Claude (o como respaldo).

Salida en entregables/paquete_proyecto_claude/:
  01_Resumen_modelo_reinversion_2027.md   (se mantiene a mano; no lo sobrescribe)
  02_Codigo_ejecucion_por_pasos.md        código del orquestador y pasos nuevos (para subir al proyecto)
  Modelo_reinversion_codigo_completo_<fecha>.zip   todo el código (respaldo; no cabe en el conocimiento)

Uso:
    python scripts/generar_paquete_claude.py
"""
import zipfile
from datetime import datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SIGPRO = ROOT.parent
OUT = ROOT / "entregables" / "paquete_proyecto_claude"

NUCLEO = [
    ("src/config.py", "Configuración: rutas, bolsa (Param_Func), Fito (Hoja2), domicilio oficial"),
    ("src/excel_seguro.py", "Lectura de Excel abiertos (copia temporal) y guardado seguro"),
    ("src/parametros_2027.py", "Carga de recaudo, Fitosanitario (escalado) y Proyectos"),
    ("scripts/paso.py", "Orquestador por pasos: iniciar / todos / un paso / lista + Excel de la corrida"),
    ("scripts/_lanzar.py", "Lanzador de cada paso con lectura de Excel tolerante"),
    ("scripts/ejecutar_todo.py", "Corrida completa alterna con respaldo y comparación"),
    ("scripts/generar_domicilio_oficial.py", "Paso DOM"),
    ("scripts/generar_tabla_inversion_departamental.py", "Paso E7"),
    ("scripts/generar_tabla_proyectos_formulados.py", "Paso E8"),
    ("../.vscode/launch.json", "Menú F5 de VS Code"),
]
INCLUIR_ZIP = ["scripts", "src", "tests", "docs"]
SUELTOS_ZIP = ["README.md", "requirements.txt", "requirements-dev.txt", "pyproject.toml", "EJECUTAR_MODELO.bat",
               "PREPARACION_LOCAL.md", "ORDEN_EJECUCION_MODELO.xlsx", "data/Proyectos_formulados_2027.xlsx",
               "entregables/paquete_proyecto_claude/01_Resumen_modelo_reinversion_2027.md"]


def main() -> int:
    OUT.mkdir(parents=True, exist_ok=True)
    sello = datetime.now().strftime("%Y-%m-%d")

    partes = [f"# Código de ejecución por pasos — modelo de reinversión FNFH 2027 ({sello})\n",
              "Código del orquestador y de los pasos agregados. El resto de scripts (GS, P0-P2, T1-T6, E1-E6, Q) "
              "está en el .zip de respaldo. Ver 01_Resumen para el orden de los 26 pasos.\n"]
    for rel, desc in NUCLEO:
        ruta = (ROOT / rel).resolve()
        if not ruta.exists():
            continue
        leng = "json" if ruta.suffix == ".json" else "python"
        partes.append(f"\n## `{rel.replace('../', 'SIGPRO/')}` — {desc}\n\n```{leng}\n{ruta.read_text(encoding='utf-8')}\n```\n")
    codigo = OUT / "02_Codigo_ejecucion_por_pasos.md"
    codigo.write_text("".join(partes), encoding="utf-8")

    zip_path = OUT / f"Modelo_reinversion_codigo_completo_{sello}.zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for carpeta in INCLUIR_ZIP:
            for f in (ROOT / carpeta).rglob("*"):
                if f.is_file() and "__pycache__" not in f.parts and ".tmp." not in f.name:
                    z.write(f, f"Modelo de reinversión/{f.relative_to(ROOT).as_posix()}")
        for rel in SUELTOS_ZIP:
            f = ROOT / rel
            if f.exists():
                z.write(f, f"Modelo de reinversión/{rel}")
        lj = SIGPRO / ".vscode" / "launch.json"
        if lj.exists():
            z.write(lj, ".vscode/launch.json")

    print(f"{codigo.name}: {codigo.stat().st_size / 1024:,.0f} KB")
    print(f"{zip_path.name}: {zip_path.stat().st_size / 1024:,.0f} KB")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
