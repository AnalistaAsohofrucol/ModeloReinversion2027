r"""
Tablas de la presentación como PowerPoint con tablas nativas (editables al importar en Canva).

Mismo diseño de las diapositivas 40-47 del Canva: fondo azul 073E88, panel claro redondeado,
títulos en Poppins, tablas en Open Sans, encabezado azul con letra blanca, filas alternas,
la columna por la que se ordena (de mayor a menor) en degradé azul con ▼ y fila de total azul.

Lo llama scripts/generar_tablas_presentacion.py después de cada corrida.
Salida: entregables/Tablas_presentacion_Canva.pptx
"""
from pathlib import Path

import pandas as pd
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

AZUL = "073E88"
AZUL_CLARO = "9AB3D4"      # extremo claro del degradé
PANEL = "F5F7F7"
CEBRA = "EEF2F8"
TEXTO = "101419"
BLANCO = "FFFFFF"
F_TIT = "Poppins"
F_TXT = "Open Sans"
ANCHO, ALTO = 20.0, 11.25   # pulgadas, como el Canva (1920 x 1080)


# ── formatos ──────────────────────────────────────────────────────────────────

def pesos(v, signo=True):
    if pd.isna(v) or abs(v) < 0.5:
        return "-"
    s = f"{abs(v):,.0f}".replace(",", ".")
    s = ("$" if signo else "") + s
    return "-" + s if v < 0 else s


def decimal(v, n=6):
    return f"{v:.{n}f}".replace(".", ",")


def pct(v):
    return f"{v * 100:.1f} %".replace(".", ",")


def _rgb(h):
    return RGBColor.from_string(h)


def _mezcla(frac):
    """0 = claro, 1 = azul oscuro."""
    a, b = [int(AZUL_CLARO[i:i + 2], 16) for i in (0, 2, 4)], [int(AZUL[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{round(x + (y - x) * frac):02X}" for x, y in zip(a, b))


# ── piezas de la diapositiva ─────────────────────────────────────────────────

def _diapositiva(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg = s.background.fill
    bg.solid()
    bg.fore_color.rgb = _rgb(AZUL)
    p = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.42), Inches(0.26), Inches(19.17), Inches(10.73))
    p.adjustments[0] = 0.04
    p.fill.solid()
    p.fill.fore_color.rgb = _rgb(PANEL)
    p.line.fill.background()
    p.shadow.inherit = False
    p.name = "Panel"
    return s


def _texto(s, txt, x, y, w, h, tam, negrita=False, fuente=F_TXT, alin=PP_ALIGN.CENTER, nombre=None):
    tb = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    par = tf.paragraphs[0]
    par.alignment = alin
    r = par.add_run()
    r.text = txt
    r.font.size = Pt(tam)
    r.font.bold = negrita
    r.font.name = fuente
    r.font.color.rgb = _rgb(TEXTO)
    if nombre:
        tb.name = nombre
    return tb


def _celda(c, txt, tam, color_txt, relleno, negrita=False, alin=PP_ALIGN.RIGHT):
    c.text = ""
    tf = c.text_frame
    tf.word_wrap = True
    par = tf.paragraphs[0]
    par.alignment = alin
    r = par.add_run()
    r.text = str(txt)
    r.font.size = Pt(tam)
    r.font.bold = negrita
    r.font.name = F_TXT
    r.font.color.rgb = _rgb(color_txt)
    c.fill.solid()
    c.fill.fore_color.rgb = _rgb(relleno)
    c.margin_left = c.margin_right = Emu(76200)
    c.margin_top = c.margin_bottom = Emu(19050)
    c.vertical_anchor = MSO_ANCHOR.MIDDLE


REGISTRO = []   # (hoja, título, encabezados, filas, valores_clave, col_clave, rango, total) para el Excel


def _tabla(s, encab, filas, valores_clave, col_clave, x, y, anchos, alto_fila, tam, rango, total=None,
           tam_enc=10.5, hoja=None):
    """filas: listas de textos. valores_clave: números de la columna ordenada (para el degradé).
    rango: (mín, máx) común a las dos partes de una tabla partida, para que el degradé continúe."""
    if hoja:
        REGISTRO.append((hoja, list(encab), [list(f) for f in filas], list(valores_clave), col_clave, rango, total))
    n = len(filas) + 1 + (1 if total else 0)
    sh = s.shapes.add_table(n, len(encab), Inches(x), Inches(y), Inches(sum(anchos)), Inches(alto_fila * n))
    sh.name = "Tabla"
    t = sh.table
    tblPr = t._tbl.tblPr
    tblPr.set("firstRow", "0")
    tblPr.set("bandRow", "0")
    for j, a in enumerate(anchos):
        t.columns[j].width = Inches(a)
    for i in range(n):
        t.rows[i].height = Inches(alto_fila)
    for j, e in enumerate(encab):
        _celda(t.cell(0, j), e + (" ▼" if j == col_clave else ""), tam_enc, BLANCO, AZUL, True, PP_ALIGN.CENTER)
    vmin, vmax = rango
    for i, (fila, v) in enumerate(zip(filas, valores_clave), 1):
        cebra = CEBRA if i % 2 == 0 else BLANCO
        for j, txt in enumerate(fila):
            alin = PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT
            if j == col_clave:
                frac = 0.0 if vmax == vmin else max(0.0, min(1.0, (v - vmin) / (vmax - vmin)))
                _celda(t.cell(i, j), txt, tam, BLANCO if frac > 0.45 else TEXTO, _mezcla(frac), True, alin)
            else:
                _celda(t.cell(i, j), txt, tam, TEXTO, cebra, False, alin)
    if total:
        for j, txt in enumerate(total):
            _celda(t.cell(n - 1, j), txt, tam, BLANCO, AZUL, True, PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT)
    return sh


def _partes(df, corte):
    return df.iloc[:corte], df.iloc[corte:]


# ── diapositivas ─────────────────────────────────────────────────────────────

def generar(salida: Path, t5, v, e8, reg, nombres, regiones, corrida=None):
    REGISTRO.clear()
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(ANCHO), Inches(ALTO)
    nombre = lambda d: nombres.get(d, d)
    nota = f"Corrida {corrida}. " if corrida else ""

    # 40-41  T5 por share del modelo
    d = t5.sort_values("share_modelo", ascending=False).reset_index(drop=True)
    d["Adicional"] = d["Monto_Final"] - d["Piso_Legal_50"]
    enc = ["Departamento", "Recaudo 2027", "Recaudo domicilio", "Meta mínima de inversión 50 %", "Share modelo (paso 4)",
           "Monto modelo bruto", "Asignación adicional (Fomento)", "Monto final"]
    fila = lambda r: [nombre(r.Departamento.upper()), pesos(r.Recaudo_2027), pesos(r.Recaudo_Domicilio),
                      pesos(r.Piso_Legal_50), decimal(r.share_modelo), pesos(r.Monto_Modelo_Bruto),
                      pesos(r.Adicional), pesos(r.Monto_Final)]
    tot = ["TOTAL NACIONAL", pesos(d.Recaudo_2027.sum()), pesos(d.Recaudo_Domicilio.sum()), pesos(d.Piso_Legal_50.sum()),
           decimal(d.share_modelo.sum(), 2), pesos(d.Monto_Modelo_Bruto.sum()), pesos(d.Adicional.sum()),
           pesos(d.Monto_Final.sum())]
    rango = (d.share_modelo.min(), d.share_modelo.max())
    anchos = [2.4, 2.24, 2.24, 2.14, 1.72, 2.24, 2.14, 2.24]
    for k, p in enumerate(_partes(d, 14)):
        s = _diapositiva(prs)
        _texto(s, "PASO 5: ASIGNACIÓN MODELO DE DISTRIBUCIÓN", 1.04, 1.0, 17.92, 1.6, 54, True, F_TIT, nombre="Título")
        _tabla(s, enc, [fila(r) for r in p.itertuples()], list(p.share_modelo), 4, 1.33, 3.2, anchos, 0.417, 12.75,
               rango, total=tot if k == 1 else None, hoja=f"D{40 + k} Paso 5 ({k + 1} de 2)")
        s.notes_slide.notes_text_frame.text = f"{nota}Diapositiva {40 + k}. Ordenada por share del modelo (paso 4)."

    # 42-43  T6 por monto final
    d = v.sort_values("Monto_Final", ascending=False).reset_index(drop=True)
    enc = ["Departamento", "Monto final", "PNFH", "Fitosanitario", "Proyectos"]
    fila = lambda r: [nombre(r.Departamento.upper()), pesos(r.Monto_Final), pesos(r.PNFH), pesos(r.Fitosanitario),
                      pesos(r.Proyectos)]
    tot = ["TOTAL NACIONAL"] + [pesos(d[c].sum()) for c in ["Monto_Final", "PNFH", "Fitosanitario", "Proyectos"]]
    rango = (d.Monto_Final.min(), d.Monto_Final.max())
    subt = ["Tarea de consolidación: toma la cascada ya resuelta del paso 5 y la transforma en entregable con la "
            "verificación de pesos en la inversión.",
            "Entra: dataset del paso 1, las predicciones LOOCV de los pasos 2 y 3 y la cascada del paso 5 (que ya trabaja a escala del "
            "valor neto disponible de inversión 2027; el paso 6 no reescala nada)."]
    for k, p in enumerate(_partes(d, 13)):
        s = _diapositiva(prs)
        _texto(s, "Paso 6: Validación de Entregable Final", 2.0, 1.1, 16.0, 0.9, 28, True, F_TIT, nombre="Título")
        _texto(s, subt[k], 3.0, 2.0, 14.0, 0.9, 18, nombre="Subtítulo")
        _tabla(s, enc, [fila(r) for r in p.itertuples()], list(p.Monto_Final), 1, 2.81, 3.1, [3.54] + [2.71] * 4,
               0.417, 15, rango, total=tot if k == 1 else None, hoja=f"D{42 + k} Paso 6 ({k + 1} de 2)")
        _texto(s, "Validación de entregable final por departamentos", 2.08, 10.0, 15.83, 0.42, 18, nombre="Pie")
        s.notes_slide.notes_text_frame.text = f"{nota}Diapositiva {42 + k}. Ordenada por monto final."

    # 44  Regiones por meta mínima
    r_ = reg[reg["Región"] != "Total"].sort_values("Meta mínima de inversión (50 %)", ascending=False)
    rt = reg[reg["Región"] == "Total"].iloc[0]
    enc = ["Región", "Meta mínima de inversión", "Valor disponible para invertir", "Total formulado",
           "Cumplimiento meta mínima de inversión"]
    filas = [[regiones.get(r["Región"], r["Región"]), pesos(r["Meta mínima de inversión (50 %)"]),
              pesos(r["Pendiente por formular"]), pesos(r["Total formulado"]),
              f"{r['Cumplimiento meta mínima'] * 100:.0f} %"] for _, r in r_.iterrows()]
    tot = ["TOTAL NACIONAL", pesos(rt["Meta mínima de inversión (50 %)"]), pesos(rt["Pendiente por formular"]),
           pesos(rt["Total formulado"]), f"{rt['Cumplimiento meta mínima'] * 100:.0f} %"]
    m = r_["Meta mínima de inversión (50 %)"]
    s = _diapositiva(prs)
    _texto(s, "Paso 6: Validación Final por Regiones", 2.0, 1.7, 16.0, 1.0, 32, True, F_TIT, nombre="Título")
    _tabla(s, enc, filas, list(m), 1, 2.19, 3.44, [4.38, 3.02, 3.02, 3.02, 2.19], 0.573, 17.25,
           (m.min(), m.max()), total=tot, tam_enc=12, hoja="D44 Regiones")
    _texto(s, "Regiones según la clasificación del DANE (respuesta a PQRS, radicado 202610035454).", 2.19, 8.4,
           15.62, 0.42, 16, nombre="Pie")
    s.notes_slide.notes_text_frame.text = f"{nota}Diapositiva 44. Ordenada por meta mínima de inversión."

    # 44A  Totales de la asignación final (misma tabla de totales del Word, sección 9.1)
    t8 = e8[e8["Departamento"] == "Total"].iloc[0]
    ini, fin = e8.columns.get_loc("Proyección de inversión 2027") + 1, e8.columns.get_loc("Total formulado")
    corto_ = {"Arándanos DT-TR0020": "Arándanos", "Reservorios Valle y Antioquia": "Tanques Valle y Antioquia"}
    conceptos = [("Meta mínima de inversión (50 %)", t8["Meta mínima de inversión (50 %)"]),
                 ("Proyección de inversión 2027", t8["Proyección de inversión 2027"])]
    conceptos += [(corto_.get(c, c), t8[c]) for c in e8.columns[ini:fin]]
    conceptos += [("Total formulado", t8["Total formulado"])]
    s = _diapositiva(prs)
    _texto(s, "Asignación final: total nacional", 2.0, 0.8, 16.0, 1.0, 32, True, F_TIT, nombre="Título")
    _tabla(s, ["Concepto", "Valor"], [[c, pesos(v)] for c, v in conceptos], [0.0] * len(conceptos), 1, 5.0, 2.1,
           [6.2, 3.8], 0.6, 16, (0.0, 1.0),
           total=["Valor disponible para invertir (proyección − total formulado)", pesos(t8["Por formular (resta directa)"])],
           tam_enc=13, hoja="D44A Totales")
    s.notes_slide.notes_text_frame.text = (f"{nota}Diapositiva nueva después de la 44 (regiones). Totales de la "
                                           "asignación final; el detalle por departamento está en las diapositivas 46-47.")

    # 45  Frutas y hortalizas por proyección
    det = e8[e8["Departamento"] != "Total"].sort_values("Proyección de inversión 2027", ascending=False)
    enc = ["Departamento", "Proyección 2027", "Share frutas", "Share hortalizas", "Posible inversión en frutas",
           "Posible inversión en hortalizas"]
    filas = [[nombre(r["Departamento"]), pesos(r["Proyección de inversión 2027"]), pct(r["Share frutas"]),
              pct(r["Share hortalizas"]), pesos(r["Posible inversión en frutas"]),
              pesos(r["Posible inversión en hortalizas"])] for _, r in det.iterrows()]
    pf, ph = t8["Posible inversión en frutas"], t8["Posible inversión en hortalizas"]
    tot = ["TOTAL NACIONAL", pesos(t8["Proyección de inversión 2027"]), pct(pf / (pf + ph)), pct(ph / (pf + ph)),
           pesos(pf), pesos(ph)]
    pr = det["Proyección de inversión 2027"]
    s = _diapositiva(prs)
    _texto(s, "Posible inversión 2027 en frutas y hortalizas por departamento", 0.94, 4.0, 4.2, 2.4, 28, True,
           F_TXT, nombre="Título")
    _tabla(s, enc, filas, list(pr), 1, 5.42, 0.47, [2.6, 2.45, 1.56, 1.72, 2.6, 2.6], 0.349, 14.25,
           (pr.min(), pr.max()), total=tot, hoja="D45 Frutas y hortalizas")
    s.notes_slide.notes_text_frame.text = (f"{nota}Diapositiva 45. Ordenada por proyección 2027. Share por recaudo "
                                           "en origen 2027; valores orientativos, no mandatorios.")

    # 46-47  Asignación final por total formulado
    ini, fin = e8.columns.get_loc("Proyección de inversión 2027") + 1, e8.columns.get_loc("Total formulado")
    cols_proy = list(e8.columns[ini:fin])
    corto = lambda c: c.replace("Arándanos DT-TR0020", "Arándanos").replace("Reservorios Valle y Antioquia",
                                                                            "Tanques Valle y Antioquia")
    d = det.sort_values("Total formulado", ascending=False).reset_index(drop=True)
    enc = ["Departamento", "Meta mínima de inversión", "Proyección 2027"] + [corto(c) for c in cols_proy] + \
          ["Total formulado", "Valor disponible para invertir"]
    col_tf = len(enc) - 2
    fila = lambda r: [nombre(r["Departamento"]), pesos(r["Meta mínima de inversión (50 %)"], False),
                      pesos(r["Proyección de inversión 2027"], False)] + \
                     [pesos(r[c], False) for c in cols_proy] + \
                     [pesos(r["Total formulado"], False), pesos(r["Por formular (resta directa)"], False)]
    tot = ["TOTAL NACIONAL", pesos(t8["Meta mínima de inversión (50 %)"], False),
           pesos(t8["Proyección de inversión 2027"], False)] + [pesos(t8[c], False) for c in cols_proy] + \
          [pesos(t8["Total formulado"], False), pesos(t8["Por formular (resta directa)"], False)]
    rango = (d["Total formulado"].min(), d["Total formulado"].max())
    resto = (18.46 - 1.83) / (len(enc) - 1)
    for k, p in enumerate(_partes(d, 13)):
        s = _diapositiva(prs)
        _texto(s, "ASIGNACIÓN FINAL", 1.04, 0.9 if k == 0 else 0.3, 17.92, 1.25, 60, True, F_TIT, nombre="Título")
        _tabla(s, enc, [fila(r) for _, r in p.iterrows()], list(p["Total formulado"]), col_tf, 0.77,
               2.7 if k == 0 else 1.7, [1.83] + [resto] * (len(enc) - 1), 0.417, 12, rango,
               total=tot if k == 1 else None, tam_enc=10, hoja=f"D{46 + k} Asignación final ({k + 1} de 2)")
        s.notes_slide.notes_text_frame.text = (f"{nota}Diapositiva {46 + k}. Ordenada por total formulado. "
                                               "«Valor disponible para invertir» = proyección − total formulado; ningún departamento queda en negativo.")

    salida.parent.mkdir(parents=True, exist_ok=True)
    prs.save(salida)
    return salida
