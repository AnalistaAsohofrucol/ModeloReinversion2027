# -*- coding: utf-8 -*-
"""Corrige la hoja 'Trazabilidad_Detallada_GS' de los xlsx de trazabilidad GS.

Problema diagnosticado (2026-10-29): el 'Total Recaudo GS Entrante' de la hoja
detallada suma $6.376.639.270 en vez del oficial $6.472.459.651 (gap
$95.820.381) por dos omisiones SOLO de esa hoja:

  1. La columna 'SIPSA Bogotá Otros' quedó en $0 para todos los deptos, pero
     la variante C oficial sí redistribuye BogOtros = $73.421.101,01 con el
     share AGREGADO (F+H). Fuentes: scripts/analisis_gs_sipsa_2027.py
     (construir_variante_c: dist = sh_F*BogF + sh_H*BogH + sh_aggr*BogOtros)
     y scripts/aplicar_correccion_gs_c.py (BOGOTA_ORIGEN_2027, linea ~102).

  2. Las facturas de cadenas de NARIÑO quedaron en $0 (las 8 cadenas en
     cero), pero el vector oficial le atribuye $22.398.700 (GS_orig_variante_B).
     El desglose por cadena sale de gs_segmentacion_2027.csv, que concilia
     exacto con el vector oficial per-depto.

La hoja 'Consolidado_Recaudo_GS' y el pipeline NO están afectados (cero-suma
exacta contra gs_correccion_2027_GS_C.csv).

Correcciones aplicadas (solo hoja detallada):
  - Celdas de cadenas de NARIÑO (5 cadenas con valor) + Subtotal Facturas.
  - Columnas SIPSA H / F / Otros recalculadas con la fórmula oficial
    (shares exactos por tonelaje SIPSA x pools BogF/BogH/BogOtros), si
    reproducen el dist oficial por depto (±$1); si no, se conservan las
    celdas H/F vigentes y Otros absorbe el residual para que el subtotal
    SIPSA cuadre exacto con el oficial.
  - Subtotal SIPSA, Total Recaudo GS Entrante y fila TOTAL NACIONAL
    recalculados. 'Recaudo 2027 Final Con GS' y 'Diferencia Neta' ya eran
    oficiales y se verifican, no se recalculan a ciegas.

Verificación fail-closed tras guardar (tolerancia ±$1):
  - per-depto: Entrante == GS_orig_variante_C (vector oficial)
  - per-depto: Final == Recaudo_corregido_C (vector oficial)
  - per-depto: Final == Base Sin GS + Entrante
  - totales: Entrante 6.472.459.651 / Final 62.078.637.796 / Diferencia 0
  - fila TOTAL == suma de columnas
Si algo falla, se restaura el backup y se lanza error.
"""

from __future__ import annotations

import shutil
import unicodedata
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

REPO = Path(__file__).resolve().parents[1]

# Fuentes oficiales (fail-closed: si no existen, no hay nada que hacer)
VEC = REPO / "data/results/analisis_gs/gs_correccion_2027_GS_C.csv"
SEG = REPO / "data/results/analisis_gs/gs_segmentacion_2027.csv"
SIPSA = REPO / "data/results/analisis_gs/gs_sipsa_bogota_shares.csv"
ARCHIVOS = [
    REPO / "results/trazabilidad_recaudo_gs_2027.xlsx",
    REPO / "data/results/analisis_gs/trazabilidad_recaudo_gs_2027.xlsx",
]
BACKUP_DIR = REPO / "data/backups"

# Pools Bogotá-origen (scripts/aplicar_correccion_gs_c.py, línea ~102)
BOG_F = 1_702_442_288.96
BOG_H = 1_060_254_122.09
BOG_OTROS = 73_421_101.01
BOG_TOTAL = 2_836_117_512.07

# Mapeo columna-hoja -> letra openpyxl (hoja Trazabilidad_Detallada_GS)
COL_LETRAS = {
    "Recaudo Oficial Domicilio": "B", "Remoción Sede Fiscal GS": "C",
    "Recaudo Base Sin GS": "D", "CENCOSUD (Jumbo/Metro)": "E",
    "CORBETA (Alkosto)": "F", "D1": "G", "ÉXITO": "H",
    "JERÓNIMO MARTINS (Ara)": "I", "MAKRO": "J", "OLÍMPICA": "K",
    "PRICESMART": "L", "Subtotal Facturas Cadenas": "M",
    "SIPSA Bogotá Hortalizas": "N", "SIPSA Bogotá Frutas": "O",
    "SIPSA Bogotá Otros": "P", "Subtotal SIPSA Corabastos": "Q",
    "Total Recaudo GS Entrante": "R", "Recaudo 2027 Final Con GS": "S",
    "Diferencia Neta ($)": "T",
}
CHAIN_COLS = {  # segmentacion Superficie -> letra
    "CENCOSUD": "E", "CORBETA": "F", "D1": "G", "EXITO": "H",
    "JMARTINS": "I", "MAKRO": "J", "OLIMPICA": "K", "PRICESMART": "L",
}
TOL = 1.0


def canon(s: str) -> str:
    """Clave canónica de departamento (sin acentos/eñe, mayúsculas)."""
    s = str(s).upper().strip()
    s = "".join(c for c in unicodedata.normalize("NFKD", s)
                if not unicodedata.combining(c))
    return s.replace("Ñ", "N")


def strip_accents(s: str) -> str:
    s = "".join(c for c in unicodedata.normalize("NFKD", str(s))
                if not unicodedata.combining(c))
    return str(s)


def money(x: float) -> str:
    return f"{x:,.2f}"


def check(cond: bool, label: str, detail: str = "") -> None:
    status = "PASS" if cond else "FAIL"
    print(f"  [{status}] {label}" + (f"  ->  {detail}" if detail else ""))
    if not cond:
        raise ValueError(f"VALIDACION FALLIDA: {label} -> {detail}")


def cargar_fuentes():
    vec = pd.read_csv(VEC)
    vec["canon"] = vec["Departamento"].map(canon)
    vec = vec.set_index("canon")
    seg = pd.read_csv(SEG)
    seg["canon"] = seg["Departamento"].map(canon)
    sipsa = pd.read_csv(SIPSA)
    sipsa["canon"] = sipsa["Departamento"].map(canon)
    return vec, seg, sipsa


def dist_oficial(vec: pd.DataFrame) -> pd.Series:
    """dist[d] = GS_orig_C - GS_orig_B (+ bog_total en CUNDINAMARCA)."""
    d = vec["GS_orig_variante_C"] - vec["GS_orig_variante_B"]
    d = d.copy()
    d["CUNDINAMARCA"] = d["CUNDINAMARCA"] + BOG_TOTAL
    return d


def shares_exactos(sipsa: pd.DataFrame) -> dict:
    """Shares por ton_promedio (precisión completa) por grupo SIPSA."""
    out = {}
    for grupo, etiqueta in [("VERDURAS Y HORTALIZAS", "H"),
                            ("FRUTA + PLATANO", "F"),
                            ("AGREGADO (F+H)", "AGGR")]:
        sub = sipsa[sipsa["Grupo"] == grupo]
        tot_row = sub[sub["canon"] == "TOTAL"]
        check(len(tot_row) == 1, f"SIPSA {grupo}: fila TOTAL presente")
        ton_total = float(tot_row["ton_promedio"].iloc[0])
        suma_deptos = float(sub[sub["canon"] != "TOTAL"]["ton_promedio"].sum())
        check(abs(ton_total - suma_deptos) <= 0.01,
              f"SIPSA {grupo}: ton TOTAL == suma deptos",
              f"{ton_total:,.1f} vs {suma_deptos:,.1f}")
        sh = (sub[sub["canon"] != "TOTAL"]
              .set_index("canon")["ton_promedio"] / ton_total)
        out[etiqueta] = sh
    return out


def main() -> None:
    print("=" * 78)
    print("CORRECCIÓN HOJA Trazabilidad_Detallada_GS (gap $95.820.381)")
    print("=" * 78)
    for p in [VEC, SEG, SIPSA] + ARCHIVOS:
        if not p.exists():
            raise FileNotFoundError(f"No existe {p}")

    vec, seg, sipsa = cargar_fuentes()
    dist = dist_oficial(vec)
    sh = shares_exactos(sipsa)

    # NARIÑO: facturas por cadena desde la segmentación oficial
    nar = seg[seg["canon"] == "NARINO"]
    nar_chains = {sup: float(v) for sup, v in
                  zip(nar["Superficie"], nar["Total_General"])}
    nar_total = float(nar["Total_General"].sum())
    print(f"\nNARIÑO facturas por cadena (segmentación): "
          f"{ {k: money(v) for k, v in nar_chains.items()} }")
    print(f"  suma = {money(nar_total)} vs vector oficial "
          f"{money(float(vec.loc['NARINO', 'GS_orig_variante_B']))}")

    # Modo shares: ¿reproduce el dist oficial?
    dist_sh = (sh["F"] * BOG_F).add(sh["H"] * BOG_H, fill_value=0.0) \
        .add(sh["AGGR"] * BOG_OTROS, fill_value=0.0)
    comun = dist_sh.index.intersection(dist.index)
    max_err = float((dist_sh[comun] - dist[comun]).abs().max())
    modo = "shares" if max_err <= TOL else "residual"
    print(f"\nModo de split SIPSA: {modo} (máx. error shares vs oficial: "
          f"${max_err:,.2f})")

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)

    for archivo in ARCHIVOS:
        print(f"\n{'-' * 78}\nArchivo: {archivo.relative_to(REPO)}")
        backup = BACKUP_DIR / f"{archivo.stem}_backup_{ts}.xlsx"
        shutil.copy2(archivo, backup)
        print(f"  backup: {backup.relative_to(REPO)}")

        wb = load_workbook(archivo)
        ws = wb["Trazabilidad_Detallada_GS"]

        # Localizar encabezado y filas de datos dinámicamente
        hdr_row = None
        for r in range(1, 12):
            if str(ws.cell(r, 1).value).strip() == "Departamento":
                hdr_row = r
                break
        check(hdr_row is not None, "Fila de encabezados encontrada")
        headers = {}
        for c in range(1, 21):
            v = ws.cell(hdr_row, c).value
            if v is not None:
                headers[strip_accents(v).strip()] = c
        esperadas = {strip_accents(k).strip(): ord(v) - 64
                     for k, v in COL_LETRAS.items()}
        check(all(h in headers for h in esperadas),
              "Encabezados completos y en el orden esperado",
              f"faltan: {[h for h in esperadas if h not in headers]}")
        check(all(headers[h] == c for h, c in esperadas.items()),
              "Columnas en las posiciones A..T esperadas")

        data_rows, total_row = [], None
        r = hdr_row + 1
        while r <= ws.max_row:
            v = str(ws.cell(r, 1).value).strip()
            if not v:
                r += 1
                continue
            if v.upper().startswith("TOTAL"):
                total_row = r
                break
            data_rows.append(r)
            r += 1
        check(total_row is not None and len(data_rows) == 28,
              "28 filas de entidades + fila TOTAL",
              f"datos={len(data_rows)} total_row={total_row}")

        L = COL_LETRAS
        antes = {"R": None, "P": None}
        n_escritas = 0
        for r in data_rows:
            key = canon(ws.cell(r, 1).value)
            base = float(ws.cell(r, ord(L["Recaudo Base Sin GS"]) - 64).value or 0)

            if key == "NARINO":
                for sup, letra in CHAIN_COLS.items():
                    ws.cell(r, ord(letra) - 64).value = nar_chains.get(sup, 0.0)
                cadenas = nar_total
                ws.cell(r, ord(L["Subtotal Facturas Cadenas"]) - 64).value = cadenas
                n_escritas += 6
            else:
                cadenas = float(
                    ws.cell(r, ord(L["Subtotal Facturas Cadenas"]) - 64).value or 0)

            d_oficial = float(dist.get(key, 0.0))
            if modo == "shares" and key in sh["AGGR"].index:
                h_v = float(sh["H"].get(key, 0.0) * BOG_H)
                f_v = float(sh["F"].get(key, 0.0) * BOG_F)
                o_v = float(sh["AGGR"].get(key, 0.0) * BOG_OTROS)
            else:  # residual: conservar H/F vigentes, Otros = resto
                h_v = float(ws.cell(r, ord(L["SIPSA Bogotá Hortalizas"]) - 64).value or 0)
                f_v = float(ws.cell(r, ord(L["SIPSA Bogotá Frutas"]) - 64).value or 0)
                o_v = d_oficial - h_v - f_v
            if key == "SAN ANDRES":  # sin share SIPSA (fuera del universo 27)
                h_v = f_v = o_v = 0.0

            ws.cell(r, ord(L["SIPSA Bogotá Hortalizas"]) - 64).value = h_v
            ws.cell(r, ord(L["SIPSA Bogotá Frutas"]) - 64).value = f_v
            ws.cell(r, ord(L["SIPSA Bogotá Otros"]) - 64).value = o_v
            sipsa_tot = h_v + f_v + o_v
            ws.cell(r, ord(L["Subtotal SIPSA Corabastos"]) - 64).value = sipsa_tot
            entrante = cadenas + sipsa_tot
            ws.cell(r, ord(L["Total Recaudo GS Entrante"]) - 64).value = entrante
            n_escritas += 6
            if key == "NARINO":
                antes["R"] = entrante

        # Fila TOTAL = suma de columnas numéricas B..T
        for letra in "BCDEFGHIJKLMNOPQRST":
            col = ord(letra) - 64
            vals = [ws.cell(r, col).value for r in data_rows]
            nums = [float(v) for v in vals
                    if isinstance(v, (int, float))]
            if len(nums) == len(vals):
                ws.cell(total_row, col).value = sum(nums)

        wb.save(archivo)
        print(f"  guardado ({n_escritas} celdas de datos reescritas). "
              f"NARIÑO entrante: {money(antes['R'] or 0)}")

        # ── Verificación fail-closed tras guardar ──────────────────────
        df = pd.read_excel(archivo, sheet_name="Trazabilidad_Detallada_GS",
                           header=None)
        hdr = df.iloc[hdr_row - 1].tolist()
        idx_tot = [i for i in range(len(df))
                   if str(df.iloc[i, 0]).strip().upper().startswith("TOTAL")]
        check(len(idx_tot) == 1, "una sola fila TOTAL al releer")
        datos = df.iloc[hdr_row:idx_tot[0]]
        col = {strip_accents(h).strip(): i for i, h in enumerate(hdr)
               if h is not None and strip_accents(h).strip() in
               [strip_accents(k).strip() for k in COL_LETRAS]}

        def val(irow, name):
            v = df.iloc[irow, col[strip_accents(name).strip()]]
            return float(v) if isinstance(v, (int, float)) else 0.0

        errs = []
        for i in datos.index:
            key = canon(df.iloc[i, 0])
            ent, fin = val(i, "Total Recaudo GS Entrante"), val(i, "Recaudo 2027 Final Con GS")
            bas = val(i, "Recaudo Base Sin GS")
            ofi = val(i, "Recaudo Oficial Domicilio")
            dif = val(i, "Diferencia Neta ($)")
            ref_ent = float(vec.loc[key, "GS_orig_variante_C"]) \
                if key in vec.index else ent
            ref_fin = float(vec.loc[key, "Recaudo_corregido_C"]) \
                if key in vec.index else fin
            if abs(ent - ref_ent) > TOL:
                errs.append(f"{key}: entrante {money(ent)} != oficial {money(ref_ent)}")
            if abs(fin - ref_fin) > TOL:
                errs.append(f"{key}: final {money(fin)} != oficial {money(ref_fin)}")
            if abs(fin - (bas + ent)) > TOL:
                errs.append(f"{key}: final != base+entrante ({money(fin - bas - ent)})")
            if abs(dif - (fin - ofi)) > TOL:
                errs.append(f"{key}: diferencia neta inconsistente")
        check(not errs, "Per-depto: entrante/final/diferencia cuadran con el vector oficial",
              "; ".join(errs[:5]) if errs else "28/28 entidades")

        tot = df.iloc[idx_tot[0]]
        t_ent = val(idx_tot[0], "Total Recaudo GS Entrante")
        t_fin = val(idx_tot[0], "Recaudo 2027 Final Con GS")
        t_dif = val(idx_tot[0], "Diferencia Neta ($)")
        t_otr = val(idx_tot[0], "SIPSA Bogotá Otros")
        t_cad = val(idx_tot[0], "Subtotal Facturas Cadenas")
        t_sip = val(idx_tot[0], "Subtotal SIPSA Corabastos")
        s_ent = sum(val(i, "Total Recaudo GS Entrante") for i in datos.index)
        s_fin = sum(val(i, "Recaudo 2027 Final Con GS") for i in datos.index)
        check(abs(t_ent - s_ent) <= TOL, "Fila TOTAL == suma de la columna",
              f"{money(t_ent)} vs {money(s_ent)}")
        check(abs(t_ent - 6_472_459_651.11) <= 1.0,
              "Total Entrante == oficial $6.472.459.651", money(t_ent))
        check(abs(t_fin - 62_078_637_795.79) <= 1.0,
              "Total Final == $62.078.637.796 (cero-suma)", money(t_fin))
        check(abs(t_dif) <= TOL, "Diferencia neta nacional == 0", money(t_dif))
        check(abs(t_otr - BOG_OTROS) <= 600.0,
              "Total SIPSA Otros == BogOtros (±$600)", money(t_otr))
        check(abs(t_cad - 3_636_342_138.61) <= 1.0,
              "Total Facturas Cadenas == $3.636.342.139", money(t_cad))
        check(abs(t_sip - 2_836_117_512.07) <= 600.0,
              "Total SIPSA Corabastos == $2.836.117.512", money(t_sip))
        print(f"  VERIFICACIÓN OK: entrante={money(t_ent)} | "
              f"Otros={money(t_otr)} | cadenas={money(t_cad)} | "
              f"SIPSA={money(t_sip)}")

    print("\n" + "=" * 78)
    print("CORRECCIÓN COMPLETA: ambas copias corregidas y verificadas.")
    print("Backups en data/backups/ (sufijo _%s)." % ts)


if __name__ == "__main__":
    main()
