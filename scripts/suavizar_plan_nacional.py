"""Ajuste de la distribución territorial del Plan Nacional (decisiones del usuario, 9 y 11-dic-2026).

No toca el modelo: solo cambia los porcentajes del Plan Nacional en la tabla de proyectos formulados (E8).
El total del Plan no cambia.

Regla (Corrida 12):
  1. Base = distribución original del Plan (data/Proyectos_formulados_2027.xlsx, hoja Plan_Nacional_pct),
     para que el ajuste no se acumule entre corridas.
  2. Todo departamento cuyos proyectos formulados superan su proyección cede, de su Plan, exactamente ese
     exceso. Así ningún departamento queda con «por formular» negativo.
  3. Cundinamarca recibe Plan hasta que le queden POR_FORMULAR_CUNDINAMARCA pesos por formular.
  4. El resto de lo cedido va a los departamentos con Plan y con pendiente positivo (Antioquia y Urabá, Valle,
     Risaralda, Santander, Meta), en proporción a su pendiente. En Antioquia el aumento va a la fila Antioquia;
     Urabá conserva su porcentaje.
  5. Los departamentos sin Plan (Atlántico, Arauca, Caquetá) conservan su pendiente.
  Resultado: todos los pendientes son positivos o cero y suman la proyección total menos lo formulado.

Corrida 11 (9-dic): solo cedían los 17 departamentos con sobreinversión, en parte, hasta que Cundinamarca
formulara su meta mínima.

Escribe los porcentajes nuevos en PROYECTOS_FORMULADOS_PATH (copia _C11) y una hoja «Suavizado» con el detalle.
Uso: python scripts/suavizar_plan_nacional.py   (después de T5/T6 y antes de E8)
"""
import sys
from pathlib import Path

import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(ROOT / "scripts"))
from src.config import PROYECTOS_FORMULADOS_PATH, leer_excel_seguro  # noqa: E402
import generar_tabla_proyectos_formulados as e8  # noqa: E402

ORIGINAL = ROOT / "data" / "Proyectos_formulados_2027.xlsx"
DESTINO = "CUNDINAMARCA"
POR_FORMULAR_CUNDINAMARCA = 1_243_000_000.0   # decisión del usuario, 11-dic-2026
DECIMALES = 12                                 # porcentajes con 12 decimales: sin residuo de redondeo


def main():
    if PROYECTOS_FORMULADOS_PATH.resolve() == ORIGINAL.resolve():
        raise SystemExit("PROYECTOS_FORMULADOS_PATH apunta al archivo original: no se sobrescribe.")
    e8.PROYECTOS_FORMULADOS_PATH = ORIGINAL          # tabla con la distribución ORIGINAL del Plan
    t = e8.construir()[0]
    t = t[t["Departamento"] != "Total"].set_index("Departamento", drop=False)
    if DESTINO not in t.index:
        raise SystemExit(f"{DESTINO} no está en la tabla")

    plan = t["Plan Nacional"].astype(float)
    saldo = (t["Proyección de inversión 2027"] - t["Total formulado"]).astype(float)

    # 1) Los que se pasan ceden exactamente su exceso (sin pasar de su Plan)
    exceso = (-saldo).clip(lower=0)
    recorte = pd.concat([exceso, plan], axis=1).min(axis=1)
    sin_cubrir = exceso - recorte
    if (sin_cubrir > 1).any():
        raise SystemExit("Departamentos cuyo exceso no viene del Plan: "
                         + ", ".join(f"{d} {v:,.0f}" for d, v in sin_cubrir[sin_cubrir > 1].items()))
    cedido = float(recorte.sum())

    # 2) Cundinamarca recibe hasta dejar su pendiente objetivo
    a_destino = float(saldo[DESTINO] - POR_FORMULAR_CUNDINAMARCA)
    if a_destino < 0:
        raise SystemExit(f"{DESTINO} ya tiene menos de ${POR_FORMULAR_CUNDINAMARCA:,.0f} por formular.")
    if a_destino > cedido:
        raise SystemExit(f"No alcanza: se ceden ${cedido:,.0f} y {DESTINO} necesita ${a_destino:,.0f}.")

    # 3) El resto, a los departamentos con Plan y pendiente positivo, en proporción a su pendiente
    resto = cedido - a_destino
    receptores = saldo[(saldo > 0) & (plan > 0) & (saldo.index != DESTINO)]
    if resto > float(receptores.sum()) + 1:
        raise SystemExit(f"El resto (${resto:,.0f}) supera el pendiente de los receptores "
                         f"(${receptores.sum():,.0f}): quedarían negativos.")
    recibe = pd.Series(0.0, index=t.index)
    recibe[receptores.index] = resto * receptores / receptores.sum()
    recibe[DESTINO] = a_destino
    plan_nuevo = plan - recorte + recibe

    # Porcentajes nuevos sobre la hoja original. La hoja se normaliza al leerla, así que se conserva la suma
    # original de los porcentajes. Urabá conserva su porcentaje; el ajuste de Antioquia va a su fila.
    orig = leer_excel_seguro(ORIGINAL, sheet_name="Plan_Nacional_pct")
    orig = orig[orig.iloc[:, 0].notna() & pd.to_numeric(orig.iloc[:, 1], errors="coerce").notna()]
    suma = float(orig.iloc[:, 1].sum())
    total_plan = float(plan.sum())
    uraba = float(orig.loc[orig.iloc[:, 0].astype(str).str.upper().str.contains("URAB"), orig.columns[1]].sum())
    wb = openpyxl.load_workbook(PROYECTOS_FORMULADOS_PATH)
    ws = wb["Plan_Nacional_pct"]
    cambios = []
    for fila in ws.iter_rows(min_row=2):
        nombre, celda = fila[0].value, fila[1]
        if nombre is None or not isinstance(celda.value, (int, float)) or "URAB" in str(nombre).upper():
            continue
        k = e8._clave(nombre)
        if k not in plan_nuevo.index:
            continue
        antes = float(orig.loc[orig.iloc[:, 0] == nombre].iloc[0, 1])
        nuevo = plan_nuevo[k] / total_plan * suma
        if k == "ANTIOQUIA":
            nuevo -= uraba
        nuevo = round(nuevo, DECIMALES)
        celda.value = nuevo
        if abs(nuevo - antes) > 1e-9:
            cambios.append((nombre, antes, nuevo))
    if "Suavizado" in wb.sheetnames:
        del wb["Suavizado"]
    s = wb.create_sheet("Suavizado")
    s.append(["Departamento", "Proyección 2027", "Meta mínima de inversión (50 %)", "Plan original",
              "Por formular con el Plan original", "Cede (exceso)", "Recibe", "Plan ajustado",
              "Por formular con el Plan ajustado"])
    for d in t.index:
        s.append([d, float(t.at[d, "Proyección de inversión 2027"]), float(t.at[d, "Meta mínima de inversión (50 %)"]),
                  float(plan[d]), float(saldo[d]), float(recorte[d]), float(recibe[d]), float(plan_nuevo[d]),
                  float(saldo[d] + recorte[d] - recibe[d])])
    s.append([])
    s.append([f"Ceden su exceso {int((recorte > 0).sum())} departamentos: ${cedido:,.0f}. {DESTINO} recibe "
              f"${a_destino:,.0f} y queda con ${POR_FORMULAR_CUNDINAMARCA:,.0f} por formular; el resto, "
              f"${resto:,.0f}, va a {', '.join(receptores.index)} en proporción a su pendiente."])
    wb.save(PROYECTOS_FORMULADOS_PATH)
    print(f"Ceden {int((recorte > 0).sum())} departamentos: ${cedido:,.0f}")
    print(f"{DESTINO} recibe ${a_destino:,.0f} (queda con ${POR_FORMULAR_CUNDINAMARCA:,.0f} por formular)")
    print(f"Resto ${resto:,.0f} a: " + ", ".join(f"{d} ${v:,.0f}" for d, v in recibe[receptores.index].items()))
    for n, a, b in cambios:
        print(f"  {n:22s} {a:8.4f} % -> {b:10.6f} %")


if __name__ == "__main__":
    main()
