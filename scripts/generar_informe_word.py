#!/usr/bin/env python
r"""
Genera el informe Word del Modelo de Reinversión FNFH 2027 con los resultados
vigentes (Corrida 6) leídos de las salidas del modelo.

Entrada  : salidas del modelo (data/results, results), ParamFunc2.xlsx y el
           informe anterior (para tablas históricas que no cambian: planteamiento
           inicial, grandes superficies por cadena, SIPSA Bogotá, escenarios).
Salida   : entregables/Informe_Modelo_Reinversion_FNFH_2027.docx

Uso:
    python scripts/generar_informe_word.py --informe-anterior "<ruta .docx anterior>"
"""
import argparse
import re
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from src.config import (BOLSA_2027, FITO_2027_TOTAL, PARAM_FUNC_PATH, PROYECTOS_2027_TOTAL,  # noqa: E402
                        PISO_FRACCION, PROYECTOS_FORMULADOS_PATH, RECAUDO_2027_TOTAL, RESERVA_2027,
                        N_DEPTOS_MODELO, EXCLUDED_SIN_RECAUDO, leer_excel_seguro)
sys.path.insert(0, str(Path(__file__).resolve().parent))
PF = PARAM_FUNC_PATH.name  # archivo de parámetros vigente (p. ej. ParamFunc3.xlsx)

SALIDA = ROOT / "entregables" / "Informe_Modelo_Reinversion_FNFH_2027.docx"
# Definición única de la meta mínima (11-dic-2026): se usa igual en el Resumen, el objetivo, la sección 9 y el glosario.
DEF_META = ("el 50 % de su participación en el recaudo 2027, corregido hacia el departamento de origen, aplicado sobre "
            "el valor neto disponible de inversión")


def completar_meta(txt: str) -> str:
    """«meta mínima» → «meta mínima de inversión» (sin duplicar si ya lo dice)."""
    txt = re.sub(r"([Mm])eta mínima(?! de inversión)", lambda m: m.group(1) + "eta mínima de inversión", txt)
    # Corrida 13: «asignación adicional» siempre como «asignación adicional (Fomento)»
    txt = re.sub(r"([Aa])signación adicional(?! \(Fomento\))", lambda m: m.group(1) + "signación adicional (Fomento)", txt)
    # Corrida 13: «pendiente por formular» / «por formular» → «valor disponible para invertir»
    txt = re.sub(r"[Pp]endiente por formular", lambda m: ("V" if m.group(0)[0] == "P" else "v") + "alor disponible para invertir", txt)
    txt = re.sub(r"\bPor formular\b", "Valor disponible para invertir", txt)
    # Decisión 11-dic-2026: un solo término, «valor neto disponible de inversión», en todo el documento
    return re.sub(r"([Vv])alor [Nn]eto (?:disponible (?:para|de) inversión|de inversión|disponible(?! de inversión))",
                  lambda m: m.group(1) + "alor neto disponible de inversión", txt)

# Preferencia del usuario (4-dic-2026): nada en verde; solo negro y escala de grises.
# Se conservan los nombres de las constantes para no tocar el resto del código.
VERDE = "D9D9D9"          # encabezado de tablas (gris claro, texto negro)
VERDE_LINEA = "808080"    # líneas de tabla (gris)
VERDE_TXT = RGBColor(0x00, 0x00, 0x00)  # títulos en negro
ENCAB_TXT = RGBColor(0x00, 0x00, 0x00)  # texto del encabezado de tablas
FUENTE = "Arial"

NOMBRES = {
    "ANTIOQUIA": "Antioquia", "ARAUCA": "Arauca", "ATLANTICO": "Atlántico", "BOLIVAR": "Bolívar",
    "BOYACA": "Boyacá", "CALDAS": "Caldas", "CAQUETA": "Caquetá", "CASANARE": "Casanare", "CAUCA": "Cauca",
    "CESAR": "Cesar", "CHOCO": "Chocó", "CORDOBA": "Córdoba", "CUNDINAMARCA": "Cundinamarca",
    "GUAVIARE": "Guaviare", "HUILA": "Huila", "LA GUAJIRA": "La Guajira", "MAGDALENA": "Magdalena",
    "META": "Meta", "NARIÑO": "Nariño", "NORTE DE SANTANDER": "Norte de Santander", "PUTUMAYO": "Putumayo",
    "QUINDIO": "Quindío", "RISARALDA": "Risaralda", "SANTANDER": "Santander", "SUCRE": "Sucre",
    "TOLIMA": "Tolima", "VALLE DEL CAUCA": "Valle del Cauca", "SAN ANDRES": "San Andrés", "TOTAL": "Total",
    "Total": "Total",
}
REGION_TXT = {"CARIBE": "Caribe", "PACIFICA": "Pacífica", "EJE CAFETERO Y ANTIOQUIA": "Eje Cafetero y Antioquia",
              "CENTRAL": "Central", "LLANOS / ORINOQUIA": "Llanos / Orinoquía", "AMAZONIA": "Amazonía", "Total": "Total"}


# ── formato de números (estilo colombiano) ─────────────────────────────────────

def _miles(x: float, dec: int) -> str:
    s = f"{abs(x):,.{dec}f}".replace(",", "§").replace(".", ",").replace("§", ".")
    return ("-" if x < 0 else "") + s


def pesos(x, dec=0) -> str:
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return ""
    if abs(x) < 0.5 and dec == 0:
        return "-"
    return "$ " + _miles(float(x), dec) if x >= 0 else "-$ " + _miles(-float(x), dec)


def num(x, dec=4) -> str:
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return ""
    return _miles(float(x), dec)


def pct_col(valores) -> list[str]:
    """Participaciones (0-1) en porcentaje con un decimal; si un valor queda igual al de la fila anterior o
    siguiente, se muestra con dos decimales para distinguirlos."""
    v = [float(x) * 100 for x in valores]
    uno = [f"{x:.1f}" for x in v]
    out = []
    for i, x in enumerate(v):
        empate = (i > 0 and uno[i] == uno[i - 1]) or (i < len(v) - 1 and uno[i] == uno[i + 1])
        out.append(num(x, 2 if empate else 1))
    return out


def mill(x, dec=1) -> str:
    return "$" + _miles(float(x) / 1e6, dec) + " millones"


def depto(n: str) -> str:
    return NOMBRES.get(str(n).strip().upper(), NOMBRES.get(str(n).strip(), str(n).strip().title()))


def parse_num(s: str) -> float:
    t = str(s).replace("$", "").replace(" ", "").replace(" ", "")
    neg = t.startswith("-") and len(t) > 1
    t = t.lstrip("-")
    if t in ("", "-"):
        return 0.0
    t = t.replace(".", "").replace(",", ".")
    try:
        v = float(t)
    except ValueError:
        return np.nan
    return -v if neg else v


# ── utilidades de documento ───────────────────────────────────────────────────

class Informe:
    def __init__(self):
        self.doc = Document()
        self.n_tabla = 0
        self.n_fig = 0
        self.tablas_excel = []   # (n.º, título, encabezados, filas, total) para el Excel espejo
        self._ultimo_titulo = ""
        self._estilos()

    def _estilos(self):
        st = self.doc.styles
        normal = st["Normal"]
        normal.font.name = FUENTE
        normal.font.size = Pt(10.5)
        normal.element.rPr.rFonts.set(qn("w:eastAsia"), FUENTE)
        normal.paragraph_format.space_after = Pt(6)
        normal.paragraph_format.line_spacing = 1.15
        for nombre, tam, antes in [("Heading 1", 13, 18), ("Heading 2", 11.5, 12), ("Heading 3", 10.5, 10)]:
            h = st[nombre]
            h.font.name = FUENTE
            h.font.size = Pt(tam)
            h.font.bold = True
            h.font.italic = False
            h.font.color.rgb = VERDE_TXT if nombre != "Heading 3" else RGBColor(0x26, 0x26, 0x26)
            h.element.rPr.rFonts.set(qn("w:eastAsia"), FUENTE)
            rfonts = h.element.rPr.rFonts
            for att in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
                if rfonts.get(qn(att)) is not None:
                    del rfonts.attrib[qn(att)]
            rfonts.set(qn("w:ascii"), FUENTE)
            rfonts.set(qn("w:hAnsi"), FUENTE)
            rfonts.set(qn("w:cs"), FUENTE)
            h.paragraph_format.space_before = Pt(antes)
            h.paragraph_format.space_after = Pt(6)
            h.paragraph_format.keep_with_next = True
        for nombre in ("List Bullet", "List Number"):
            st[nombre].font.name = FUENTE
            st[nombre].font.size = Pt(10.5)
        sec = self.doc.sections[0]
        sec.page_width, sec.page_height = Cm(21.59), Cm(27.94)
        for s in self.doc.sections:
            self._margenes(s)
        self._encabezado(sec)

    @staticmethod
    def _margenes(s):
        s.left_margin = s.right_margin = Cm(2.2)
        s.top_margin = Cm(2.3)
        s.bottom_margin = Cm(2.0)

    def _encabezado(self, sec):
        h = sec.header.paragraphs[0]
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = h.add_run("ASOCIACIÓN HORTIFRUTÍCOLA DE COLOMBIA\nFONDO NACIONAL DE FOMENTO HORTIFRUTÍCOLA – FNFH")
        r.font.size = Pt(8.5)
        r.font.bold = True
        r.font.color.rgb = VERDE_TXT
        pb = OxmlElement("w:pBdr")
        b = OxmlElement("w:bottom")
        for k, v in {"w:val": "single", "w:sz": "6", "w:space": "4", "w:color": VERDE_LINEA}.items():
            b.set(qn(k), v)
        pb.append(b)
        h._p.get_or_add_pPr().append(pb)
        f = sec.footer.paragraphs[0]
        f.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        rr = f.add_run("Modelo de reinversión FNFH 2027, página ")
        rr.font.size = Pt(8)
        self._campo(f, "PAGE", 8)

    @staticmethod
    def _campo(p, instr, tam=8):
        r = p.add_run()
        r.font.size = Pt(tam)
        for tipo, txt in (("begin", None), (None, instr), ("end", None)):
            if tipo:
                fc = OxmlElement("w:fldChar")
                fc.set(qn("w:fldCharType"), tipo)
                r._r.append(fc)
            else:
                it = OxmlElement("w:instrText")
                it.set(qn("xml:space"), "preserve")
                it.text = f" {txt} "
                r._r.append(it)

    # texto
    def titulo(self, txt, sub=None):
        p = self.doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        r = p.add_run(txt)
        r.font.size = Pt(20)
        r.font.bold = True
        r.font.color.rgb = VERDE_TXT
        if sub:
            p2 = self.doc.add_paragraph()
            r2 = p2.add_run(sub)
            r2.font.size = Pt(11)
            r2.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

    def h1(self, t):
        return self.doc.add_heading(t, level=1)

    def h2(self, t):
        return self.doc.add_heading(t, level=2)

    def h3(self, t):
        return self.doc.add_heading(t, level=3)

    def p(self, txt, justificar=True, italica=False, tam=None, centrar=False, literal=False):
        p = self.doc.add_paragraph()
        p.alignment = (WD_ALIGN_PARAGRAPH.CENTER if centrar else
                       WD_ALIGN_PARAGRAPH.JUSTIFY if justificar else WD_ALIGN_PARAGRAPH.LEFT)
        # **negrita** en línea (literal=True respeta los asteriscos)
        for i, trozo in enumerate([txt] if literal else re.split(r"\*\*(.+?)\*\*", txt)):
            if not trozo:
                continue
            r = p.add_run(trozo)
            r.bold = (i % 2 == 1)
            r.italic = italica
            if tam:
                r.font.size = Pt(tam)
        return p

    def vinetas(self, items, estilo="List Bullet"):
        for it in items:
            p = self.p(it)
            p.style = self.doc.styles[estilo]
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    def formula(self, txt):
        p = self.p(txt, centrar=True)
        for r in p.runs:
            r.font.name = "Cambria Math"
            r.italic = True
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(8)

    def caption(self, txt, prefijo="Tabla"):
        if prefijo == "Tabla":
            self.n_tabla += 1
            n = self.n_tabla
        else:
            self.n_fig += 1
            n = self.n_fig
        p = self.doc.add_paragraph()
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(f"{prefijo} {n}. ")
        r.bold = True
        r.font.size = Pt(9.5)
        if prefijo == "Tabla":
            self._ultimo_titulo = txt
        r2 = p.add_run(txt)
        r2.font.size = Pt(9.5)
        return n

    def sig(self, k=1, prefijo="Tabla"):
        """Nombre de la tabla (o ilustración) que viene k posiciones adelante, para citarla en el texto."""
        return f"{prefijo} {(self.n_tabla if prefijo == 'Tabla' else self.n_fig) + k}"

    def fuente(self, txt):
        p = self.doc.add_paragraph()
        r = p.add_run("Fuente: " + txt)
        r.italic = True
        r.font.size = Pt(8)
        r.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
        p.paragraph_format.space_after = Pt(10)

    def imagen(self, ruta, ancho_cm=15.5):
        self.doc.add_picture(str(ruta), width=Cm(ancho_cm))
        self.doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER

    def salto(self):
        self.doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def seccion(self, horizontal: bool):
        s = self.doc.add_section(WD_SECTION.NEW_PAGE)
        ancho, alto = Cm(21.59), Cm(27.94)
        if horizontal:
            s.orientation = WD_ORIENT.LANDSCAPE
            s.page_width, s.page_height = alto, ancho
        else:
            s.orientation = WD_ORIENT.PORTRAIT
            s.page_width, s.page_height = ancho, alto
        self._margenes(s)
        if horizontal:  # más ancho útil para las tablas anchas (24,9 cm)
            s.left_margin = s.right_margin = Cm(1.5)

    def indice(self):
        p = self.doc.add_paragraph()
        r = p.add_run("Contenido")
        r.bold = True
        r.font.size = Pt(13)
        r.font.color.rgb = VERDE_TXT
        p2 = self.doc.add_paragraph()
        fld = OxmlElement("w:fldSimple")
        fld.set(qn("w:instr"), 'TOC \\o "1-2" \\h \\z \\u')
        rr = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = "Actualice el índice: clic derecho > Actualizar campos."
        rr.append(t)
        fld.append(rr)
        p2._p.append(fld)

    # tablas
    def tabla(self, encabezados, filas, anchos_cm=None, tam=8.5, total=False, alinear=None, gris_col=None):
        """alinear: lista 'l'/'r'/'c' por columna (por defecto: 1.ª izquierda, resto derecha).
        gris_col: índice de una columna numérica para sombrear en escala de grises (más oscuro = mayor)."""
        self.tablas_excel.append((self.n_tabla, self._ultimo_titulo, list(encabezados), [list(f) for f in filas], total))
        nc = len(encabezados)
        grises = {}
        if gris_col is not None:
            cuerpo = filas[:-1] if total else filas
            vals = [parse_num(f[gris_col]) for f in cuerpo]
            vmax = max([v for v in vals if not np.isnan(v)] or [1]) or 1
            for i, v in enumerate(vals):
                frac = 0 if np.isnan(v) else max(v, 0) / vmax
                nivel = int(round(242 - frac * (242 - 89)))  # F2F2F2 (claro) → 595959 (oscuro)
                grises[i + 1] = (f"{nivel:02X}" * 3, frac > 0.55)
        t = self.doc.add_table(rows=1 + len(filas), cols=nc)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        alinear = alinear or (["l"] + ["r"] * (nc - 1))
        mapa = {"l": WD_ALIGN_PARAGRAPH.LEFT, "r": WD_ALIGN_PARAGRAPH.RIGHT, "c": WD_ALIGN_PARAGRAPH.CENTER}
        tblPr = t._tbl.tblPr
        bordes = OxmlElement("w:tblBorders")
        for lado, val in (("top", "single"), ("left", "nil"), ("bottom", "single"), ("right", "nil"),
                          ("insideH", "single"), ("insideV", "nil")):
            e = OxmlElement(f"w:{lado}")
            e.set(qn("w:val"), val)
            if val != "nil":
                e.set(qn("w:sz"), "6")
                e.set(qn("w:space"), "0")
                e.set(qn("w:color"), VERDE_LINEA)
            bordes.append(e)
        tblPr.append(bordes)
        mar = OxmlElement("w:tblCellMar")
        for lado, v in (("top", 30), ("bottom", 30), ("left", 70), ("right", 70)):
            e = OxmlElement(f"w:{lado}")
            e.set(qn("w:w"), str(v))
            e.set(qn("w:type"), "dxa")
            mar.append(e)
        tblPr.append(mar)
        for i, fila in enumerate([encabezados] + list(filas)):
            row = t.rows[i]
            if i == 0:
                trPr = row._tr.get_or_add_trPr()
                th = OxmlElement("w:tblHeader")
                th.set(qn("w:val"), "true")
                trPr.append(th)
            cs = OxmlElement("w:cantSplit")
            row._tr.get_or_add_trPr().append(cs)
            es_total = total and i == len(filas)
            for j, val in enumerate(fila):
                c = row.cells[j]
                if anchos_cm:
                    c.width = Cm(anchos_cm[j])
                c.text = ""
                par = c.paragraphs[0]
                par.paragraph_format.space_after = Pt(0)
                par.paragraph_format.line_spacing = 1.0
                run = par.add_run(str(val))
                run.font.size = Pt(tam)
                run.font.name = FUENTE
                tcPr = c._tc.get_or_add_tcPr()
                if i == 0:
                    run.bold = True
                    run.font.color.rgb = ENCAB_TXT
                    par.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    shd = OxmlElement("w:shd")
                    shd.set(qn("w:val"), "clear")
                    shd.set(qn("w:color"), "auto")
                    shd.set(qn("w:fill"), VERDE)
                    tcPr.append(shd)
                    va = OxmlElement("w:vAlign")
                    va.set(qn("w:val"), "center")
                    tcPr.append(va)
                else:
                    par.alignment = mapa[alinear[j]]
                    if str(val).startswith("-$") or (str(val).startswith("-") and len(str(val)) > 1 and str(val)[1].isdigit()):
                        run.font.color.rgb = RGBColor(0x00, 0x00, 0x00)
                    if j == gris_col and i in grises:
                        relleno, oscuro = grises[i]
                        shd = OxmlElement("w:shd")
                        shd.set(qn("w:val"), "clear")
                        shd.set(qn("w:color"), "auto")
                        shd.set(qn("w:fill"), relleno)
                        tcPr.append(shd)
                        if oscuro:
                            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
                        run.bold = True
                if es_total:
                    run.bold = True
                    tb = OxmlElement("w:tcBorders")
                    top = OxmlElement("w:top")
                    for k, v in {"w:val": "double", "w:sz": "6", "w:space": "0", "w:color": "000000"}.items():
                        top.set(qn(k), v)
                    tb.append(top)
                    tcPr.append(tb)
                    shd = OxmlElement("w:shd")
                    shd.set(qn("w:val"), "clear")
                    shd.set(qn("w:color"), "auto")
                    shd.set(qn("w:fill"), "F2F2F2")
                    tcPr.append(shd)
        if anchos_cm:
            grid = t._tbl.tblGrid
            for j, gc in enumerate(grid.findall(qn("w:gridCol"))):
                gc.set(qn("w:w"), str(int(anchos_cm[j] * 567)))
        self.doc.add_paragraph().paragraph_format.space_after = Pt(0)
        return t

    def guardar(self, ruta: Path):
        ruta.parent.mkdir(parents=True, exist_ok=True)
        # Decisión 11-dic-2026: «meta mínima» siempre como «meta mínima de inversión» (texto, títulos y tablas)
        parrafos = list(self.doc.paragraphs)
        for tb in self.doc.tables:
            for fila in tb.rows:
                for celda in fila.cells:
                    parrafos.extend(celda.paragraphs)
        for par in parrafos:
            for run in par.runs:
                nuevo = completar_meta(run.text)
                if nuevo != run.text:
                    run.text = nuevo
        self.doc.save(ruta)

    def guardar_excel(self, ruta: Path):
        """Excel espejo del informe: una hoja por tabla, con números reales y el formato en grises del Word."""
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

        def a_valor(txt):
            s = str(txt).strip()
            if re.fullmatch(r"-?\$? ?-?[\d.]+(,\d+)?", s.replace("$ ", "$").replace("-$", "-")) and any(ch.isdigit() for ch in s):
                v = parse_num(s)
                if not np.isnan(v):
                    return v, ('"$" #,##0;-"$" #,##0' if "$" in s else ("#,##0" if "," not in s else "0.0000"))
            m = re.fullmatch(r"(-?[\d.]+(,\d+)?) %", s)
            if m:
                return parse_num(m.group(1)) / 100, "0.0%"
            return s, None

        wb = Workbook()
        idx = wb.active
        idx.title = "Índice"
        idx.append(["Hoja", "N.º en el Word", "Título"])
        verde = PatternFill("solid", fgColor=VERDE)
        linea = Side(style="thin", color=VERDE_LINEA)
        for k, (n, titulo, enc, filas, total) in enumerate(self.tablas_excel, 1):
            titulo = completar_meta(titulo)
            enc = [completar_meta(str(x)) for x in enc]
            filas = [[completar_meta(x) if isinstance(x, str) else x for x in f] for f in filas]
            nombre = f"T{k:02d}"
            idx.append([nombre, f"Tabla {n}" if titulo != "Glosario" else "Glosario", titulo])
            ws = wb.create_sheet(nombre)
            ws.append([titulo])
            ws["A1"].font = Font(name=FUENTE, bold=True, size=11, color="000000")
            ws.append(enc)
            for c in ws[2]:
                c.font = Font(name=FUENTE, bold=True, color="000000", size=10)
                c.fill = verde
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            for i, f in enumerate(filas):
                fila_xl = []
                formatos = []
                for v in f:
                    val, fmt = a_valor(v)
                    fila_xl.append(val)
                    formatos.append(fmt)
                ws.append(fila_xl)
                r = ws.max_row
                es_total = total and i == len(filas) - 1
                for j, fmt in enumerate(formatos, 1):
                    c = ws.cell(r, j)
                    c.font = Font(name=FUENTE, size=10, bold=es_total)
                    c.border = Border(bottom=linea)
                    if fmt:
                        c.number_format = fmt
                    if es_total:
                        c.fill = PatternFill("solid", fgColor="F2F2F2")
            for j in range(1, len(enc) + 1):
                larg = max([len(str(enc[j - 1]))] + [len(str(f[j - 1])) for f in filas if j - 1 < len(f)])
                ws.column_dimensions[ws.cell(2, j).column_letter].width = min(60, max(10, larg + 2))
            ws.freeze_panes = "B3"
        for c in idx[1]:
            c.font = Font(name=FUENTE, bold=True, color="000000")
            c.fill = verde
        idx.column_dimensions["A"].width = 8
        idx.column_dimensions["B"].width = 16
        idx.column_dimensions["C"].width = 110
        ruta.parent.mkdir(parents=True, exist_ok=True)
        wb.save(ruta)


# ── datos ─────────────────────────────────────────────────────────────────────

# Enlaces de consulta (tabla 24). Texto visible corto; la dirección completa queda en el hipervínculo.
# Actualizar aquí si cambia algún enlace (7-dic-2026).
ENLACES = [
    ("Presentación Modelo de Reinversión 2027", "canva.link/bey255s0216t5i7",
     "https://canva.link/bey255s0216t5i7"),
    ("Repositorio Modelo de Reinversión 2027", "github.com/AnalistaAsohofrucol/ModeloReinversion2027",
     "https://github.com/AnalistaAsohofrucol/ModeloReinversion2027"),
    ("Informe Modelo de Reinversión 2027 (PDF)", "SharePoint: Informe_Modelo_Reinversion_FNFH_2027.pdf",
     "https://asohofrucol2-my.sharepoint.com/:b:/r/personal/prof_presupuestal2_asohofrucol_com_co/Documents/"
     "VERSI%C3%93N%202%20PIG%20FNFH%20A%C3%91O%202027%2028-11-2026/Modelo%20de%20reinversi%C3%B3n%202027/"
     "Informe_Modelo_Reinversion_FNFH_2027.pdf?d=wd4af48efa77547db9db4c8aa4987384b&csf=1&web=1&e=pTHXT8"),
    ("Data, resultados y evidencias Modelo de Reinversión 2027", "SharePoint: carpeta Modelo de reinversión 2027",
     "https://asohofrucol2-my.sharepoint.com/:f:/r/personal/prof_presupuestal2_asohofrucol_com_co/Documents/"
     "VERSI%C3%93N%202%20PIG%20FNFH%20A%C3%91O%202027%2028-11-2026/Modelo%20de%20reinversi%C3%B3n%202027"
     "?d=w396458f231624a0fbe360f58433ae8d3&csf=1&web=1&e=uTIeFb"),
]


def hipervinculo(par, texto, url, tam=8):
    """Agrega a un párrafo un hipervínculo en negro subrayado (sin color, como el resto del informe)."""
    r_id = par.part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
                              is_external=True)
    h = OxmlElement("w:hyperlink")
    h.set(qn("r:id"), r_id)
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    for tag, val in (("w:rFonts", None), ("w:color", "000000"), ("w:u", "single"), ("w:sz", str(int(tam * 2)))):
        e = OxmlElement(tag)
        if tag == "w:rFonts":
            e.set(qn("w:ascii"), FUENTE)
            e.set(qn("w:hAnsi"), FUENTE)
        else:
            e.set(qn("w:val"), val)
        rpr.append(e)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.text = texto
    r.append(t)
    h.append(r)
    par._p.append(h)


def cargar(informe_anterior: Path):
    R = ROOT / "data" / "results"
    E = R / "evidencia"
    d = {}
    d["asig"] = pd.read_csv(R / "05_asignacion_final.csv")
    d["ridge"] = pd.read_csv(E / "t2_loocv_ridge_por_depto_C7.csv")
    d["rf"] = pd.read_csv(E / "t3_loocv_rf_por_depto_C7.csv")
    d["cons"] = pd.read_csv(E / "t3_consistencia_ridge_rf_C7.csv")
    d["t4"] = pd.read_csv(E / "t4_comparacion_por_depto_C7.csv")
    d["t4m"] = pd.read_csv(E / "t4_metricas_contraste_C7.csv").iloc[0]
    d["m_ridge"] = pd.read_csv(E / "t2_metricas_ridge_C7.csv").iloc[0]
    d["m_rf"] = pd.read_csv(E / "t3_metricas_rf_C7.csv").iloc[0]
    d["imp"] = pd.read_csv(E / "t3_importancia_permutacion_C7.csv")
    d["coef"] = pd.read_csv(E / "t2_coeficientes_ridge_C7.csv")
    d["out"] = pd.read_csv(E / "t1_outliers_por_depto_C7.csv")
    d["ds"] = pd.read_csv(ROOT / "data" / "processed" / "dataset_share_C7.csv")
    gs = pd.read_csv(R / "analisis_gs" / "gs_correccion_2027_GS_C.csv")
    # Decisión 11-dic-2026: los departamentos sin recaudo propio (Guaviare) no reciben recaudo con origen Bogotá;
    # su parte se reparte con las participaciones SIPSA de los demás (paso GV) y la tabla muestra ese resultado.
    traza = ROOT / "results" / "recaudo_sin_guaviare_2027.xlsx"
    if EXCLUDED_SIN_RECAUDO and traza.exists():
        aj = pd.read_excel(traza, sheet_name="Recaudo").set_index("Departamento")["Ajuste por exclusión"]
        gs = gs[~gs["Departamento"].isin(EXCLUDED_SIN_RECAUDO)].copy()
        ajuste = gs["Departamento"].map(aj).fillna(0.0)
        gs["GS_orig_variante_C"] += ajuste
        gs["Recaudo_corregido_C"] += ajuste
    # Corrida 13: nuevo recaudador CEA (sede Atlántico, mango). Paso CEA → results/recaudo_gs_cea_2027.xlsx
    cea = ROOT / "results" / "recaudo_gs_cea_2027.xlsx"
    d["cea"] = None
    if cea.exists():
        c = pd.read_excel(cea, sheet_name="Recaudo")
        c = c[c["Departamento"] != "TOTAL"].set_index("Departamento")
        dom = -c["Remoción sede CEA"]
        orig = c["CEA al origen (reportado)"] + c["CEA origen Bogotá (SIPSA frutas)"]
        gs["GS_dom_2027"] += gs["Departamento"].map(dom).fillna(0.0)
        gs["GS_orig_variante_C"] += gs["Departamento"].map(orig).fillna(0.0)
        gs["Recaudo_corregido_C"] += gs["Departamento"].map(c["Ajuste CEA"]).fillna(0.0)
        d["cea"] = c
    d["gs"] = gs
    # Distribución del recaudo con origen Bogotá por línea, con participaciones SIPSA sin los excluidos
    from excluir_recaudo_sin_alcance import BOLSAS, SHARES
    sh = pd.read_csv(SHARES)
    sh = sh[(sh["Departamento"] != "TOTAL") & ~sh["Departamento"].isin(EXCLUDED_SIN_RECAUDO)]
    col = {"VERDURAS Y HORTALIZAS": "Hortalizas", "FRUTA + PLATANO": "Frutas", "AGREGADO (F+H)": "Otros"}
    partes = []
    for grupo, bolsa in BOLSAS.items():
        g = sh[sh["Grupo"] == grupo].set_index("Departamento")["share"]
        partes.append((bolsa * g / g.sum()).rename(col[grupo]))
    bog = pd.concat(partes, axis=1).fillna(0.0)[["Hortalizas", "Frutas", "Otros"]]
    if d["cea"] is not None:  # lo que CEA declara con origen Bogotá es mango: línea de frutas
        bog["Frutas"] = bog["Frutas"].add(d["cea"]["CEA origen Bogotá (SIPSA frutas)"], fill_value=0.0)
        bog = bog.fillna(0.0)
    bog["Subtotal"] = bog.sum(axis=1)
    d["bogota"] = bog.sort_values("Subtotal", ascending=False)
    d["e7"] = pd.read_excel(ROOT / "results" / "tabla_inversion_departamental_2027.xlsx", sheet_name="Inversión departamental")
    d["e8"] = pd.read_excel(ROOT / "results" / "tabla_proyectos_formulados_2027.xlsx", sheet_name="Proyectos formulados")
    d["e8r"] = pd.read_excel(ROOT / "results" / "tabla_proyectos_formulados_2027.xlsx", sheet_name="Resumen por región")
    pf = leer_excel_seguro(PARAM_FUNC_PATH, sheet_name="Param_Func", header=None)
    # Las etiquetas del libro de parámetros traen «2026» copiado en la fila de gastos de funcionamiento: la vigencia es 2027.
    _vig = lambda t: re.sub(r"\b2026\b", "2027", t) if isinstance(t, str) else t  # noqa: E731
    d["pf_gastos"] = [(_vig(pf.iloc[i, 0]), float(pf.iloc[i, 1])) for i in range(1, 5)]
    # Filas (A)…(F) del cálculo del valor neto hasta la fila «Valor neto de inversión» (incluida).
    # Desde la Corrida 11 la fila (F) es la reserva que no se reinvierte (la etiqueta del libro viene copiada).
    d["pf_neto"] = []
    for i in range(1, len(pf)):
        etq = pf.iloc[i, 3]
        if not isinstance(etq, str) or pd.isna(pf.iloc[i, 4]):
            continue
        etq = _vig(" ".join(etq.replace("\n", " ").split()))
        if etq.upper().startswith("(F)"):
            etq = "(F) Reserva del Fondo (no se reinvierte)"
        d["pf_neto"].append((etq, float(pf.iloc[i, 4])))
        if etq.lower().startswith("valor neto de inversi"):
            break
    ant = Document(informe_anterior)
    d["ant"] = [[[c.text.strip() for c in r.cells] for r in t.rows] for t in ant.tables]
    return d


def _dedup(fila):
    out = []
    for x in fila:
        if not out or out[-1] != x:
            out.append(x)
    return out


# ── gráfico ───────────────────────────────────────────────────────────────────

def grafico_consistencia(cons: pd.DataFrame, ruta: Path):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    x = cons["share_predicha_ridge"] * 100
    y = cons["share_predicha_rf"] * 100
    r = np.corrcoef(x, y)[0, 1]
    rho = pd.Series(x).rank().corr(pd.Series(y).rank())
    fig, ax = plt.subplots(figsize=(7.2, 5.2), dpi=200)
    lim = max(x.max(), y.max()) * 1.08
    ax.plot([0, lim], [0, lim], ls="--", lw=1.2, color="#8C8C8C", zorder=1)
    ax.text(lim * 0.97, lim * 0.93, "Igualdad 1:1", color="#6E6E6E", fontsize=8, ha="right")
    ax.scatter(x, y, s=46, color="#404040", edgecolor="white", linewidth=1.5, zorder=3)
    # pocas etiquetas, con desplazamientos fijos para que no se monten
    destacar = {"ANTIOQUIA": (-8, -12, "right"), "CUNDINAMARCA": (6, 6, "left"), "HUILA": (-6, 6, "right"),
                "CHOCO": (6, -2, "left"), "VALLE DEL CAUCA": (6, -12, "left")}
    for _, f in cons.iterrows():
        if f["Departamento"] in destacar:
            dx, dy, ha = destacar[f["Departamento"]]
            ax.annotate(depto(f["Departamento"]), (f["share_predicha_ridge"] * 100, f["share_predicha_rf"] * 100),
                        xytext=(dx, dy), textcoords="offset points", fontsize=7.5, color="#262626", ha=ha)
    ax.set_xlim(0, lim)
    ax.set_ylim(0, lim)
    ax.set_xlabel("Participación estimada por Ridge (%)", fontsize=9, color="#404040")
    ax.set_ylabel("Participación estimada por Random Forest (%)", fontsize=9, color="#404040")
    ax.grid(color="#E5E5E5", lw=0.6)
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    for s in ("left", "bottom"):
        ax.spines[s].set_color("#BFBFBF")
    ax.tick_params(labelsize=8, colors="#595959")
    ax.text(0.02, 0.97, f"Pearson r = {r:.3f};  Spearman ρ = {rho:.3f};  {N_DEPTOS_MODELO} departamentos".replace(".", ","),
            transform=ax.transAxes, fontsize=8.5, va="top", color="#262626")
    fig.tight_layout()
    fig.savefig(ruta)
    plt.close(fig)
    return r, rho


# ── documento ─────────────────────────────────────────────────────────────────

def construir(d, imagen_ley: Path | None) -> Informe:
    I = Informe()
    a = d["asig"]
    e7, e8, e8r = d["e7"], d["e8"], d["e8r"]
    tot7 = e7[e7["Departamento"] == "Total"].iloc[0]
    tot8 = e8[e8["Departamento"] == "Total"].iloc[0]
    meta = tot7["Meta mínima de inversión (50 %)"]
    adic = tot7["Asignación adicional"]
    proy = tot7["Proyección de inversión 2027"]
    pend = tot8["Por formular"] - tot8["Inversión adicional del Plan Nacional"]  # pendiente neto
    formulado = tot8["Total formulado"]
    mr, mf, m4 = d["m_ridge"], d["m_rf"], d["t4m"]

    # Portada
    I.titulo("Modelo de reinversión del FNFH 2027",
             "Informe de la Unidad Técnica de ASOHOFRUCOL, diciembre de 2026")
    I.p("Este documento presenta la metodología y los resultados del modelo de reinversión 2027 del Fondo "
        "Nacional de Fomento Hortifrutícola (FNFH). Las cifras corresponden a la versión vigente del modelo "
        f"y a un valor neto de inversión de {mill(BOLSA_2027)}.")
    I.indice()
    I.salto()

    # 1. Resumen
    I.h1("1. Resumen")
    I.p("El modelo de reinversión 2027 atiende las acciones de mejora que se venían planteando desde la vigencia anterior "
        "y que quedaron consignadas en el acta de la Junta Directiva del Fondo de diciembre de 2025. A partir de ellas, el "
        "modelo cambió de fondo en tres aspectos: la asignación territorial de los recursos que se reparten por encima de "
        "la meta mínima, es decir, el 50 % restante, se hace con un índice de equidad; las variables se analizan por "
        "separado para frutas y para hortalizas; y el recaudo de las grandes superficies se incorpora según el "
        "departamento de origen de los productos y no según la sede fiscal de quien paga la cuota. Los resultados fueron "
        "satisfactorios en los tres aspectos y son los que se presentan en este documento.")
    I.p(f"El modelo distribuye el valor neto de inversión 2027, {mill(BOLSA_2027)}, entre los {N_DEPTOS_MODELO} departamentos "
        "que hacen parte de su alcance. La distribución parte del recurso disponible: primero se garantiza la meta "
        "mínima de inversión de cada departamento que exige la Ley 118 de 1994, y el valor restante se asigna con un "
        "criterio de equidad territorial construido a partir de dos modelos estadísticos independientes, Ridge y "
        "Random Forest. Estos modelos aprenden del histórico de inversión del FNFH entre 2017 y 2026, es decir, de "
        "la forma en que se distribuyeron los recursos según los modelos de inversión aprobados por el Ministerio de "
        "Agricultura y Desarrollo Rural (MADR) en vigencias anteriores.")
    pn = d["pf_neto"]  # (A) meta recaudo, (B) otros ingresos, (C) superávit, (D) inversión UT y SyC, (E) funcionamiento
    I.p(f"El valor que se distribuye, {mill(BOLSA_2027)}, es menor que la meta de recaudo 2027, {mill(pn[0][1])}, porque "
        "el modelo no reparte el recaudo bruto sino el valor neto disponible para inversión. A la meta de recaudo se le "
        f"suman los otros ingresos del Fondo ({mill(pn[1][1])}, entre intereses de mora, rendimientos financieros y otros) "
        f"y el superávit ({mill(pn[2][1])}), y se le descuentan los gastos de inversión de las unidades técnicas y de "
        f"seguimiento y control ({mill(pn[3][1])}) y los gastos de funcionamiento, de recaudo y la cuota de administración "
        f"({mill(pn[4][1])})."
        + (f" Al final se separa una reserva de {mill(RESERVA_2027)}, que no se reinvierte." if RESERVA_2027 else "")
        + " El detalle está en la sección 4.")
    I.p("De conformidad con lo establecido en los artículos 8 y 14 de la Ley 118 de 1994, en concordancia con la Ley "
        "101 de 1993 y la Resolución 000532 de 2023 del Ministerio de Agricultura y Desarrollo Rural, la programación y "
        "distribución de los recursos del FNFH debe realizarse considerando tanto las obligaciones de reinversión regional "
        "como los gastos necesarios para garantizar su adecuada administración y funcionamiento. En este sentido, la "
        "estructuración presupuestal debe diferenciar los recursos provenientes del recaudo de la cuota parafiscal, los "
        "gastos de funcionamiento legalmente procedentes y los recursos destinados a la financiación de programas y "
        "proyectos de inversión, denominados valor neto disponible de inversión.")
    I.p("Bajo este enfoque, el modelo determina el porcentaje mínimo de reinversión regional del cincuenta por ciento "
        "(50 %) sobre los recursos efectivamente disponibles para inversión, una vez descontados los gastos de "
        "funcionamiento debidamente presupuestados y aprobados.")
    I.p("El resultado cumple tres condiciones:")
    I.vinetas([
        f"Meta mínima de inversión: cada departamento recibe al menos {DEF_META}. La Ley 118 de 1994 (artículo 8) "
        "exige ese mínimo por región; el modelo lo garantiza, además, en cada departamento.",
        f"Valor neto disponible de inversión 2027: la suma de lo asignado a los departamentos es igual al valor neto "
        f"disponible ({pesos(BOLSA_2027)}), con una diferencia menor a un peso.",
        "Asignación adicional (Fomento): la parte que se reparte por encima de la meta mínima sigue "
        "criterios de producción, abastecimiento, pobreza y desempeño institucional, y no la sede fiscal de quien paga "
        "la cuota.",
    ])
    I.p(f"La {I.sig()} resume las cifras principales del modelo.")
    I.caption("Cifras principales del modelo de reinversión 2027")
    I.tabla(["Concepto", "Valor"], [
        ["Meta total de recaudo 2027", pesos(RECAUDO_2027_TOTAL)],
        ["Valor neto disponible para inversión 2027", pesos(BOLSA_2027)],
        ["Meta mínima de inversión (50 %)", pesos(meta)],
        ["Asignación adicional", pesos(adic)],
        ["Proyección de inversión 2027", pesos(proy)],
        ["Proyectos de inversión formulados 2027", pesos(formulado)],
        ["Valor disponible para invertir", pesos(pend)],
    ], [11, 5], tam=9.5)
    I.fuente("Unidad Técnica ASOHOFRUCOL, modelo de reinversión 2027.")

    # 2. Problema y objetivo
    I.h1("2. Problema y objetivo del modelo")
    I.h2("2.1 Problema")
    I.p("El recaudo de la cuota de fomento hortifrutícola se concentra en las ciudades donde las grandes superficies "
        "tienen su sede corporativa, principalmente Bogotá, Medellín y Barranquilla. Por eso el recaudo aparece "
        "generado donde están las cajas de las cadenas y no donde se produce. Los departamentos productores ven poco "
        "retorno de su esfuerzo agrícola y la inversión del Fondo pierde su anclaje territorial.")
    I.p("Sin un criterio explícito de equidad la reinversión tiende a reforzar esa concentración: se invierte donde "
        "ya se recauda y se aplaza el fomento en los territorios que también lo requieren.")
    I.h2("2.2 Objetivo")
    I.p("Formular un modelo de inversión diferenciado para la reinversión de los recursos del FNFH, con "
        "metodologías específicas para frutas y para hortalizas, la distribución del recaudo por región y una "
        "actualización constante de la información. En cumplimiento del artículo 8 de la Ley 118 de 1994, el modelo "
        "debe garantizar que no menos del 50 % de los recursos recaudados en cada región se reinvierta en programas "
        "y proyectos de esa misma región de origen. El modelo verifica esa exigencia por región (sección 9.1) y, como "
        f"criterio más exigente, garantiza a cada departamento una meta mínima de inversión igual a {DEF_META}.")
    if imagen_ley and imagen_ley.exists():
        I.imagen(imagen_ley, 15)
        I.fuente("Ley 118 de 1994, artículo 8.")

    # 3. Antecedentes
    I.h1("3. Antecedentes: primer planteamiento")
    I.p("El primer planteamiento combinaba la meta mínima de la Ley 118 de 1994 con un índice de equidad "
        "(producción 40 %, SIPSA 30 % y fomento 30 %), una corrección posterior al modelo y una división por perfil "
        "productivo. Se probaron tres alternativas:")
    I.vinetas([
        "Stacking: varios modelos base (Random Forest, Gradient Boosting y Ridge) cuyas predicciones alimentaban un "
        "modelo final de regresión lineal con validación de cinco particiones.",
        "Random Forest: 100 árboles de decisión entrenados con submuestras aleatorias de los datos.",
        "Ridge: regresión lineal con regularización (alpha = 10).",
    ])
    I.p("También se evaluó un modelo gravitacional, que seguía el flujo físico de la producción. Como casi toda la "
        "producción gravita hacia Bogotá, ese modelo sobreasignaba recursos a Cundinamarca.")
    I.p("Este esquema se descartó por tres razones. El reparto salía del índice de equidad inicial (S1) y no de los "
        "modelos, que solo actuaban como auditores; las asignaciones de los tres modelos eran prácticamente idénticas "
        "a ese índice; y los modelos se entrenaban contra el mismo índice S1, lo que producía un ajuste aparente "
        "cercano a 1 sin valor "
        "de evidencia. Además, al modelar pesos y no porcentajes, los departamentos grandes dominaban el error y "
        "los pequeños quedaban desatendidos. Por eso el modelo vigente trabaja con participaciones (shares). "
        f"La {I.sig()} muestra la asignación que producían las alternativas del primer planteamiento.")
    t_ant = d["ant"][1]
    filas = []
    excl_txt = {depto(x) for x in EXCLUDED_SIN_RECAUDO}
    for r in t_ant[1:]:
        r = _dedup(r)
        if len(r) >= 4 and r[0] not in excl_txt:
            filas.append([r[0]] + [pesos(parse_num(v)) for v in r[1:4]])
    I.caption("Asignación del primer planteamiento (Stacking, Random Forest y modelo gravitacional)")
    I.tabla(["Departamento", "Stacking", "Random Forest", "Gravitacional"], filas, [4.6, 3.8, 3.8, 3.8], tam=8)
    I.fuente("Unidad Técnica ASOHOFRUCOL, primer planteamiento del modelo (versión descartada).")
    I.p("En el planteamiento actual se usan Random Forest y Ridge como modelos independientes. Cada uno estima la "
        "participación de cada departamento y el modelo promedia ambas estimaciones.")

    # 4. Parámetros
    I.h1("4. Parámetros de funcionamiento")
    I.p(f"El modelo no reparte el recaudo bruto proyectado ({pesos(RECAUDO_2027_TOTAL)}) sino el valor neto "
        f"disponible para inversión ({pesos(BOLSA_2027)}). Ese valor resulta de sumar a la meta de recaudo los otros "
        "ingresos y el superávit, y descontar los gastos de inversión de las unidades técnicas y los gastos de "
        "funcionamiento y cuota de administración."
        + (f" Del resultado se separa una reserva de {mill(RESERVA_2027)}: ese valor queda aparte, no se reinvierte y "
           "no entra en la distribución entre departamentos." if RESERVA_2027 else "")
        + f" La {I.sig()} detalla los gastos de funcionamiento y la cuota de administración, y la {I.sig(2)} presenta "
        "el cálculo del valor neto disponible.")
    I.caption("Gastos de funcionamiento y cuota de administración del FNFH")
    gast = d["pf_gastos"]
    I.tabla(["Descripción", "Valor"], [[a_, pesos(v)] for a_, v in gast[:-1]] + [[gast[-1][0], pesos(gast[-1][1])]],
            [11, 5], tam=9.5, total=True)
    I.fuente(f"Parámetros de funcionamiento FNFH 2027 ({PF}).")
    I.caption("Cálculo del valor neto disponible de inversión 2027")
    neto = d["pf_neto"]
    I.tabla(["Descripción", "Valor"], [[a_, pesos(v)] for a_, v in neto[:-1]] +
            [["Valor neto de inversión 2027 (A + B + C − D − E" + (" − F)" if RESERVA_2027 else ")"), pesos(neto[-1][1])]],
            [11, 5], tam=9.5, total=True)
    I.fuente(f"Parámetros de funcionamiento FNFH 2027 ({PF}).")
    I.p("Los parámetros se leen directamente de la hoja de parámetros de funcionamiento. El archivo de configuración "
        "del modelo (config.py) concentra en un solo lugar las reglas oficiales: los montos disponibles, la meta "
        f"mínima del 50 %, la lista de los {N_DEPTOS_MODELO} departamentos y las fuentes de datos que debe leer cada paso. Al iniciar, "
        "el modelo verifica que cada hoja cuadre con su total oficial, con una tolerancia de un peso, y se detiene si "
        "encuentra un descuadre.")

    # 5. Datos
    I.h1("5. Datos disponibles")
    I.p(f"La {I.sig()} resume la información que alimenta el modelo: su serie, su definición y su uso.")
    I.caption("Información que alimenta el modelo de reinversión")
    datos = [
        ["Recaudo domicilio*", "2021-2026", "Recaudo histórico según la sede fiscal del pagador", "Variable de los modelos y cálculo de la fuga neta"],
        ["Recaudo origen*", "2021-2026", "Recaudo histórico atribuido al departamento de origen, separado en frutas y en hortalizas",
         "Proyección del recaudo en origen 2027 por línea, variable de los modelos, fuga neta y orientación de la posible inversión en frutas y en hortalizas"],
        ["Proyección CFH 2027*", "2027", "Proyección de la cuota de fomento con el detalle por cadena de grandes superficies", "Corrección del recaudo de grandes superficies"],
        ["Proyección de recaudo 2027 por departamento*", "2027", "Meta de recaudo 2027 por departamento, corregida hacia el origen", "Base de la meta mínima y del recaudo domicilio del modelo"],
        ["Recaudo grandes superficies*", "2027", "Recaudo de las cadenas (incluido CEA) con valor, producto y departamento de origen", "Factor de corrección territorial"],
        ["Parámetros de funcionamiento*", "2027", "Meta de recaudo, otros ingresos, superávit y gastos", "Valor neto disponible 2027"],
        ["Área y producción EVA*", "2019-2025, proyectada a 2027", "Toneladas y hectáreas de frutas y de hortalizas de las Evaluaciones Agropecuarias (UPRA)",
         "Seis variables de los modelos (producción y área total, de frutas y de hortalizas), componente de producción del índice y peso de frutas y hortalizas"],
        ["Abastecimiento SIPSA*", "2018-2026 (2026 con corte a septiembre)", "Toneladas de frutas y de hortalizas que entran a los mercados mayoristas",
         "Tres variables de los modelos (total, frutas y hortalizas, año 2026), componente de abastecimiento del índice y reparto del recaudo con origen Bogotá (promedio 2024-2025)"],
        ["Cobertura*", "2017-2026", "Productores atendidos por departamento (último año, promedio y tendencia)", "Tres variables de los modelos"],
        ["Histórico de inversión FNFH*", "2017-2026", "Inversión ejecutada por departamento según los modelos de inversión aprobados por el MADR", "Referencia que aprenden los modelos"],
        ["Índice de Pobreza Multidimensional (IPM)**", "2025", "Porcentaje de personas en pobreza multidimensional", "Componente social del índice"],
        ["Índice de Desempeño Institucional***", "2025", "Medición del desempeño institucional territorial", "Componente institucional del índice"],
        ["Regiones DANE****", "Vigente", "Agrupación de los departamentos en seis regiones", "Análisis regional"],
    ]
    I.tabla(["Información", "Serie", "Definición", "Uso en el modelo"], datos, [3.6, 2.2, 5.0, 5.4], tam=7.5,
            alinear=["l", "c", "l", "l"])
    I.p("* Área de Recaudo y Unidad Técnica de Proyectos ASOHOFRUCOL. ** DANE (2026). Pobreza multidimensional en "
        "Colombia, año 2025, anexo departamental. *** Función Pública (2026). Medición del Desempeño Institucional, "
        "vigencia 2025. **** DANE. Información para la toma de decisiones en departamentos y ciudades capitales; DANE "
        "(2026), respuesta a PQRS sobre la clasificación regional, radicado 202610035454.",
        tam=8, literal=True)
    I.p("Tres fuentes se separan en frutas y en hortalizas: las Evaluaciones Agropecuarias (producción y área), el SIPSA "
        "(abastecimiento) y el recaudo en origen. Esa separación alimenta el conjunto de datos con el que se entrenan los "
        "dos modelos, Ridge y Random Forest, que usan exactamente las mismas 19 variables: nueve de ellas vienen de la "
        "producción, el área y el abastecimiento, cada una en su total, en frutas y en hortalizas. La producción de cada "
        "línea define además el peso de frutas y de hortalizas de cada departamento, y el recaudo en origen por línea "
        "orienta la posible inversión en frutas y en hortalizas que se presenta en la sección 9.")
    I.p("Las series no tienen todas el mismo periodo porque cada fuente se toma desde el año en que tiene información "
        "departamental completa y comparable. El histórico de inversión y la cobertura de productores cubren 2017-2026: "
        "diez vigencias que suavizan el efecto de cualquier año atípico. El recaudo por domicilio y por origen cubre "
        "2021-2026, el periodo con el detalle departamental de las dos formas de registro; con esa serie se proyecta el "
        "recaudo en origen 2027. Las Evaluaciones Agropecuarias se toman desde 2019 y se proyectan a 2027 para que la "
        "producción corresponda a la vigencia que se distribuye. El SIPSA es una serie histórica: el DANE opera el "
        "componente de abastecimiento desde 2012 y el modelo dispone de la serie 2018-2026. Como variable de los modelos "
        "se usa el año 2026, con corte a septiembre, que era la información más reciente al iniciar el tratamiento de los "
        "datos; todos los departamentos se miden con el mismo corte, de enero a septiembre, de modo que la comparación "
        "entre ellos es homogénea. Para repartir el recaudo con origen Bogotá se usa el promedio 2024-2025, "
        "con dos años completos. El IPM y el desempeño institucional son indicadores "
        "estructurales y se usa su última medición publicada (2025).")
    I.p("La última Evaluación Agropecuaria publicada corresponde a 2025. El modelo no toma ese año de forma directa: "
        "proyecta la serie 2019-2025 a 2027 con suavizamiento exponencial con tendencia (método de Holt, sin componente "
        "estacional porque los datos son anuales), que da más peso a los años recientes pero amortigua los saltos de un "
        "solo año. Ese cuidado es necesario porque la serie presenta una volatilidad alta: entre 2019 y 2025, 30 de los "
        "32 departamentos con información tuvieron al menos un cambio anual mayor al 20 % en su producción de "
        "hortalizas, y 14 en la de frutas; por ejemplo, la producción de frutas de Sucre cae 53,4 % entre 2024 y 2025. "
        "Además, en el trabajo de campo del Fondo se han encontrado diferencias con la realidad: cultivos que se reportan "
        "y ya no están, cultivos que fueron reemplazados por otros y áreas significativas de algunos cultivos que no "
        "aparecen en las Evaluaciones. Las EVA siguen siendo la fuente oficial de producción a nivel nacional, pero por "
        "estas razones el modelo no depende solo de ellas: la producción se combina con el abastecimiento SIPSA, que se "
        "actualiza con mayor frecuencia, con el recaudo en origen y con la cobertura de productores del Fondo.")

    # 6. Preparación de datos
    I.h1("6. Preparación de los datos")
    I.p("Antes de entrenar los modelos se preparan los datos en cuatro pasos: la corrección del recaudo de grandes "
        "superficies, la distribución del recaudo con origen Bogotá, la proyección del recaudo en origen y la "
        "construcción de una sola llave de departamento. La corrección de grandes superficies se aplicó una vez, en "
        "octubre de 2026; en cada ejecución el modelo verifica que siga vigente.")
    I.h2("6.1 Corrección del recaudo de grandes superficies")
    I.p("Las cadenas de grandes superficies (Éxito, Olímpica, D1, Jerónimo Martins/Ara, Cencosud, "
        "Corbeta/Alkosto, PriceSmart y Makro) reportan el recaudo en sus sedes corporativas. Sin corrección, tanto la "
        "meta mínima como las variables de los modelos llevarían ese sesgo fiscal. "
        + ("Desde esta versión del modelo se incorpora un noveno recaudador, CEA, con sede fiscal en Atlántico, que "
           "recauda solo mango y reporta el origen de su recaudo por departamento; recibe el mismo tratamiento que las "
           "demás cadenas. " if d["cea"] is not None else "")
        + f"La {I.sig()} presenta la proyección de recaudo 2027 con origen atribuido, por cadena.")
    t6 = d["ant"][5]
    filas = [[_dedup(r)[0], parse_num(_dedup(r)[-1])] for r in t6[1:]]
    if d["cea"] is not None:  # CEA antes del total; el total se recalcula
        filas.insert(len(filas) - 1, ["CEA", float(-d["cea"]["Remoción sede CEA"].sum())])
        filas[-1][1] = sum(v for _, v in filas[:-1])
    filas = sorted(filas[:-1], key=lambda f: -f[1]) + [filas[-1]]
    filas = [[n, pesos(v, 0)] for n, v in filas]
    I.caption("Proyección de recaudo 2027 con origen atribuido por cadena de grandes superficies")
    I.tabla(["Cadena", "Total"], filas, [11, 5], tam=9, total=True)
    I.fuente("Proyección CFH 2027, Área de Recaudo ASOHOFRUCOL.")
    gs = d["gs"].copy()
    # Solo se remueve de la sede la parte con origen documentado (variante B/C):
    # recaudo sin GS = corregido - GS al origen; remoción = oficial - recaudo sin GS.
    gs["base"] = gs["Recaudo_corregido_C"] - gs["GS_orig_variante_C"]
    gs["remocion"] = gs["Recaudo_2027_oficial"] - gs["base"]
    I.p(f"De los {mill(gs['GS_dom_2027'].sum())} que recaudan las grandes superficies en 2027 según su domicilio, "
        f"{mill(gs['GS_orig_variante_C'].sum())} tienen el origen documentado por producto y municipio. Solo esa parte "
        "se traslada a los departamentos de origen; el valor sin origen documentado permanece en los departamentos "
        "sede. La operación es de suma cero: el total nacional del recaudo no cambia. "
        f"La {I.sig()} presenta la corrección por departamento y la {I.sig(2)}, el recaudo con origen documentado por "
        "cadena y departamento.")
    gs_ord = gs.sort_values("GS_orig_variante_C", ascending=False)  # por GS al origen (penúltima columna)
    filas = [[depto(r.Departamento), pesos(r.Recaudo_2027_oficial), pesos(r.remocion), pesos(r.base),
              pesos(r.GS_orig_variante_C), pesos(r.Recaudo_corregido_C)] for r in gs_ord.itertuples()]
    filas.append(["Total", pesos(gs["Recaudo_2027_oficial"].sum()), pesos(gs["remocion"].sum()),
                  pesos(gs["base"].sum()), pesos(gs["GS_orig_variante_C"].sum()), pesos(gs["Recaudo_corregido_C"].sum())])
    I.caption("Corrección del recaudo 2027 por departamento: recaudo oficial, remoción de la sede fiscal y "
              "asignación al origen")
    I.tabla(["Departamento", "Recaudo oficial 2027", "Remoción sede GS", "Recaudo sin GS", "GS al origen (cadenas + SIPSA)",
             "Recaudo 2027 corregido"], filas, [3.4, 2.7, 2.5, 2.7, 2.6, 2.7], tam=7.5, total=True, gris_col=4)
    I.fuente("Área de Recaudo ASOHOFRUCOL; cálculo Unidad Técnica (corrección de grandes superficies, variante C). "
             "Ordenada de mayor a menor por el recaudo de grandes superficies asignado al origen; el tono de gris más "
             "oscuro indica mayor valor.")

    I.seccion(True)
    t13 = d["ant"][12]
    enc = _dedup(t13[0])
    filas = []
    con_cea = d["cea"] is not None
    if con_cea:  # origen reportado por CEA (sin Bogotá; Urabá ya va en Antioquia)
        cea_dep = {depto(k): float(v) for k, v in d["cea"]["CEA al origen (reportado)"].items()}
    for r in t13[1:]:
        rr = r[:len(t13[0])]
        if rr[0] in excl_txt:
            continue
        vals = [parse_num(v) for v in rr[1:]]
        vals = [0.0 if np.isnan(v) else v for v in vals]
        if con_cea:
            nombre = "Total" if rr[0].lower().startswith("total") else rr[0]
            c_v = sum(cea_dep.values()) if nombre == "Total" else next(
                (v for k, v in cea_dep.items() if k.lower() == rr[0].lower()), 0.0)
            vals = vals[:-1] + [c_v, vals[-1] + c_v]
        filas.append((rr[0], vals))
    if con_cea:  # orden por subtotal, total al final
        filas = sorted(filas[:-1], key=lambda f: -f[1][-1]) + [filas[-1]]
    filas = [[n] + [pesos(v) if v else pesos(0) for v in vals] for n, vals in filas]
    I.caption("Recaudo de grandes superficies con origen documentado por cadena y departamento (sin Bogotá)")
    enc = ["Departamento", "Cencosud", "Corbeta", "D1", "Éxito", "J. Martins", "Makro", "Olímpica", "PriceSmart"]
    anchos = [3.4, 2.3, 2.3, 2.3, 2.3, 2.3, 2.3, 2.3, 2.3]
    if con_cea:
        enc, anchos = enc + ["CEA"], [3.2] + [2.1] * 9
    I.tabla(enc + ["Subtotal"], filas, anchos + [2.5], tam=7 if not con_cea else 6.5, total=True)
    I.fuente("Proyección CFH 2027 por cadena, Área de Recaudo ASOHOFRUCOL.")
    I.seccion(False)

    I.h2("6.2 Distribución del recaudo con origen Bogotá")
    I.p(f"Las cadenas declararon {mill(d['bogota']['Subtotal'].sum())} con origen Bogotá, que corresponden a su intermediación mayorista en "
        "la ciudad. Ese valor se reparte entre los departamentos que abastecen las plazas mayoristas de Bogotá, según "
        "su participación en las toneladas que reporta el SIPSA (promedio 2024-2025). El recaudo de frutas se reparte "
        "con el origen de las frutas, el de hortalizas con el de las hortalizas y la línea sin clasificar ($73,4 "
        "millones) con la participación en el abastecimiento total. Bogotá, como intermediario, no participa. "
        f"La {I.sig()} muestra el resultado por departamento.")
    bog = d["bogota"]
    filas = [[depto(k)] + [pesos(v) for v in r] for k, r in zip(bog.index, bog.values)]
    filas.append(["Total"] + [pesos(v) for v in bog.sum().values])
    I.caption("Distribución del recaudo con origen Bogotá según abastecimiento SIPSA")
    I.tabla(["Departamento", "Hortalizas", "Frutas", "Otros", "Subtotal"], filas, [4.6, 3, 3, 2.6, 3], tam=8, total=True)
    I.fuente("SIPSA (DANE), promedio 2024-2025; cálculo Unidad Técnica ASOHOFRUCOL. Participaciones calculadas sin "
             "Bogotá y sin Guaviare. Ordenada de mayor a menor por el subtotal.")
    I.h2("6.3 San Andrés, Chocó y departamentos fuera del alcance")
    I.p("Algunos departamentos requieren un tratamiento particular por la forma en que se registra su recaudo: San "
        "Andrés tiene recaudo, pero queda fuera del modelo; Chocó casi no registra recaudo por domicilio, pero sí recaudo "
        "en origen, y otros departamentos no cuentan con recaudo para inversión. A continuación se explica cada caso.")
    sa = gs[gs["Departamento"].astype(str).str.upper().str.contains("SAN ANDR")]
    sa_rec = float(sa["Recaudo_corregido_C"].sum()) if len(sa) else 108_197_793.0
    sa_meta = PISO_FRACCION * sa_rec / RECAUDO_2027_TOTAL * BOLSA_2027
    I.p(f"San Andrés tiene un recaudo proyectado corregido de {mill(sa_rec)} que forma parte del total nacional. El "
        "modelo no le asigna recursos porque no registra histórico de inversión, productores atendidos ni abastecimiento "
        "SIPSA, y tiene un régimen fiscal especial. El área sembrada y cosechada de los productos sujetos a la cuota de "
        "fomento hortifrutícola es de aproximadamente 153 hectáreas, el 33 % del área sembrada del departamento (EVA "
        "2025). Además, la mayoría de los productos gravados que se comercializan en la isla se producen en el interior "
        "del país y los reciben comercializadores de la industria hotelera y de turismo, de modo que su recaudo refleja "
        "sobre todo el consumo y no la producción local.")
    I.p(f"Por meta mínima le corresponderían {pesos(sa_meta)}, un monto con el que difícilmente se sostendría un equipo "
        "profesional el tiempo suficiente para lograr un impacto medible en la isla. En términos de la Ley 118 de 1994, "
        "San Andrés hace parte de la región Caribe, que cumple el 100 % de su meta mínima con los proyectos formulados "
        "(sección 9.1). Si San Andrés presenta una solicitud, se evaluará su condición y se podrá "
        "atender con parte del valor disponible para invertir.")
    _ch = a.set_index("Departamento").loc["CHOCO"]
    _ch_proy = float(e7.loc[e7["Departamento"] == "CHOCO", "Proyección de inversión 2027"].iloc[0])
    I.p("Chocó registra un recaudo domicilio prácticamente nulo: en la serie histórica su valor es cero y en la "
        f"proyección corregida de 2027 llega apenas a {pesos(float(_ch['Recaudo_Domicilio']))}, porque en el departamento casi "
        "no tienen sede quienes pagan la cuota de fomento. El reporte de recaudo en origen, en cambio, sí permite "
        "identificar de dónde proceden las frutas y hortalizas que se comercializan, y allí Chocó aparece con un recaudo "
        f"atribuido de {mill(float(_ch['Recaudo_Origen_Antes']))} para 2027. Así, aunque su asignación parte de un recaudo "
        "domicilio en cero, el recaudo en origen, junto con las demás variables del modelo, como la producción, el "
        "abastecimiento SIPSA y la pobreza multidimensional, le da al departamento un peso propio y una proyección de "
        f"inversión de {mill(_ch_proy)}. Esta asignación no se limita al recaudo que se registra en Urabá o en Apartadó: al "
        "trabajar con el origen, el modelo ya incorpora de forma implícita la producción del Chocó.")
    I.p("En los departamentos de Guaviare, Vichada, Guainía, Vaupés y Amazonas, donde no se dispone de recursos para "
        "inversiones del FNFH debido a la ausencia de recaudo, así como en San Andrés y Providencia, cuyo tratamiento "
        "particular se describió anteriormente, se procurará promover la articulación con las respectivas entidades "
        "territoriales, con el fin de facilitar la divulgación de convocatorias y la identificación de mecanismos "
        "alternativos de financiación a los que puedan acceder iniciativas orientadas al fortalecimiento del subsector "
        "de frutas y hortalizas.")
    I.h2("6.4 Proyección del recaudo en origen 2027")
    I.p("El recaudo en origen 2027 de cada departamento, separado en frutas y hortalizas, se proyecta con una "
        "tendencia lineal estimada por mínimos cuadrados ordinarios (MCO) sobre la serie 2021-2026. Cuando el R² de la "
        "tendencia es menor a 0,3, es decir, cuando la línea explica menos del 30 % de la variación de una serie de solo "
        "seis datos, extrapolarla no es confiable y se usa el promedio de los dos últimos años, que no supone ninguna "
        "dirección de cambio. Si un departamento tiene menos de "
        "tres años de datos se usa su último valor. Ninguna proyección puede ser negativa.")
    I.h2("6.5 Una sola llave de departamento")
    I.p("Las fuentes escriben los nombres de distinta forma (con o sin tilde, «Valle» o «Valle del Cauca», «Norte "
        "Santander»). El modelo normaliza todos los nombres con una misma regla antes de cruzar las tablas, suma Bogotá "
        f"a Cundinamarca y la subregión de Urabá a Antioquia, y deja una sola llave para los {N_DEPTOS_MODELO} departamentos.")
    I.h2("6.6 Recaudo domicilio alineado con la meta de recaudo 2027")
    I.p(f"El recaudo domicilio que usan los modelos se toma de la misma proyección oficial de recaudo 2027 que define la "
        f"meta mínima ({pesos(RECAUDO_2027_TOTAL)}). Así, la meta mínima y las variables de los modelos parten de una "
        "sola fuente.")

    # 7. Índice
    I.h1("7. Índice de equidad territorial")
    I.p("La meta mínima asegura que al menos la mitad de los recursos retorne a su territorio de origen, pero por sí "
        "sola tiende a concentrar la inversión en las zonas de mayor recaudo. Para el valor restante se usa un índice de "
        "equidad territorial, que mide de 0 a 1 la participación que le corresponde a cada departamento. El índice "
        "busca dos cosas: reconocer el esfuerzo productivo y comercial de las regiones que abastecen el país, y cerrar "
        "brechas compensando a los departamentos productores cuyo recaudo se registra en otras sedes, con prioridad para "
        "las zonas de mayor vulnerabilidad y con la capacidad institucional para ejecutar la inversión.")
    I.p("Los pesos del índice no se fijaron de antemano. Se probaron ocho escenarios con distintas combinaciones de "
        "porcentajes entre producción, abastecimiento, fomento, pobreza y desempeño institucional, y cada uno se evaluó "
        "con las mismas pruebas: su relación con el recaudo, su relación con la inversión histórica del Fondo y qué tan "
        "equilibrada queda la distribución (coeficiente de Gini). "
        f"El resultado de esas pruebas, que se presenta en la {I.sig()} al final de esta sección, llevó a elegir el "
        "escenario C7.")
    I.p("Los porcentajes de cada escenario se definieron por calibración empírica (ensayo y error): a partir de la "
        "composición inicial S1 se ajustaron los pesos de forma iterativa y se conservaron los que acercaban la "
        "distribución resultante a la inversión histórica y a la cobertura de productores del Fondo en los departamentos "
        "y regiones donde tiene intervención, sin aumentar la concentración del reparto.")
    I.p("En el escenario C7 el índice combina cinco participaciones:")
    I.vinetas([
        "Producción (30 %): participación del departamento en la producción total proyectada (frutas y hortalizas).",
        "Abastecimiento (25 %): participación en las toneladas que entran a los mercados mayoristas (SIPSA).",
        "Fomento territorial (15 %): mide la fuga de recursos, es decir, cuánto recaudo genera la producción del "
        "departamento por encima de lo que se registra pagado en él. Solo reciben peso los departamentos donde el "
        "recaudo en origen supera el recaudo domicilio.",
        "Pobreza multidimensional (15 %): IPM del DANE 2025. A mayor pobreza, mayor participación.",
        "Desempeño institucional (15 %): medición 2025. Premia la capacidad de ejecutar la inversión.",
    ])
    I.formula("Índice de equidad = 0,30·sProducción + 0,25·sAbastecimiento + 0,15·sFomento + 0,15·sIPM + 0,15·sInstitucional")
    I.p(f"Cada participación se calcula como el valor del departamento dividido por la suma de los {N_DEPTOS_MODELO} departamentos, de "
        "modo que cada componente suma 1 y el índice también.")
    t16 = d["ant"][15]
    filas = []
    for r in t16[1:]:
        filas.append([r[0], r[1].replace("Escenario ", "").replace("S1 Inicial: ", "")] +
                     [num(parse_num(v.replace(",", "§").replace(".", "").replace("§", ",")) if False else float(v.replace(",", ".")), 3) for v in r[2:5]] +
                     [num(float(r[8].replace(",", ".")), 3)])
    I.caption("Escenarios evaluados para el índice de equidad")
    I.tabla(["Escenario", "Composición", "Correlación con recaudo domicilio", "Correlación con inversión histórica",
             "Correlación con histórico promedio", "Gini"], filas, [1.8, 6.4, 2.1, 2.1, 2.1, 1.6], tam=7.5,
            alinear=["c", "l", "r", "r", "r", "r"])
    I.fuente("Unidad Técnica ASOHOFRUCOL, evaluación de escenarios del índice de equidad.")
    I.p("El C7 se eligió porque tiene la mejor correlación con la inversión histórica y con el histórico promedio, y una de las distribuciones más equilibradas (Gini más bajo). Frente al escenario inicial S1 incluye "
        "la pobreza y el desempeño institucional, que S1 no tenía en cuenta. Como la corrección de grandes superficies ya "
        "corrige buena parte de la distorsión por sede fiscal, C7 reduce el peso de la fuga al 15 % y lleva el peso de "
        "producción y abastecimiento al 55 %.")

    # 8. Modelos
    I.h1("8. Modelos de estimación")
    I.p("En lugar de predecir montos en pesos, los modelos estiman la participación porcentual (share) de cada "
        "departamento. Los departamentos tienen tamaños muy distintos: si se trabajara en pesos, los errores de los "
        "grandes dominarían el ajuste y los pequeños quedarían desatendidos. En porcentajes todos quedan en la misma "
        "escala.")
    I.p("La referencia de los modelos es el histórico de inversión del FNFH entre 2017 y 2026, es decir, la participación "
        "promedio de cada departamento en la inversión de los últimos diez años, según los modelos de inversión "
        "aprobados por el MADR en vigencias anteriores. Diez años suavizan el efecto de cualquier vigencia atípica.")
    I.p("Los dos modelos se validan dejando un departamento por fuera (LOOCV, por sus siglas en inglés): cada "
        f"departamento se estima con un modelo entrenado solo con los otros {N_DEPTOS_MODELO - 1}, de modo que sus propios datos nunca "
        "influyen en su estimación.")
    I.p(f"Con {N_DEPTOS_MODELO} departamentos y 19 variables la muestra es pequeña, y el riesgo de que un modelo se ajuste "
        "de más a los datos se controla de cuatro formas: la penalización de Ridge, los límites de profundidad y de "
        "tamaño de hoja de Random Forest, la validación dejando un departamento por fuera y el promedio de los dos "
        "modelos, que compensa los errores de cada uno.")
    I.h2("8.1 Variables y tratamiento de valores atípicos")
    I.p(f"La {I.sig()} resume las variables que usan los dos modelos, agrupadas por familia.")
    I.caption("Variables que usan los modelos")
    I.tabla(["Familia", "Variables", "Descripción"], [
        ["Producción", "Producción total, frutas y hortalizas", "Toneladas proyectadas 2027 (EVA)"],
        ["Área", "Área total, frutas y hortalizas", "Hectáreas sembradas (EVA)"],
        ["Abastecimiento", "Volumen SIPSA total, frutas y hortalizas", "Toneladas en mercados mayoristas"],
        ["Cobertura", "Productores último año, promedio 2017-2026 y tendencia", "Trayectoria del Fondo en el territorio"],
        ["Recaudo", "Recaudo domicilio, recaudo origen y fuga neta", "Recaudo en sede, en origen y su diferencia"],
        ["Presupuesto", "Presupuesto legal, presupuesto de equidad y asignación 50/50", "Referencia de la regla 50/50 anterior"],
        ["Equidad", "Índice de equidad C7", "Índice descrito en la sección 7"],
    ], [3, 6.4, 6.6], tam=8.5, alinear=["l", "l", "l"])
    I.fuente("Unidad Técnica ASOHOFRUCOL.")
    I.p("Los dos modelos usan las mismas 19 variables. Las 16 de escala grande se transforman con logaritmo y las 3 "
        "que son proporciones o pueden ser negativas (índice de equidad, fuga neta y tendencia de productores) se "
        "recortan a límites razonables (winsorización). Ninguna observación se elimina; las variables originales se "
        "conservan para trazabilidad.")
    I.p("Los valores atípicos se identifican con dos criterios: el rango intercuartílico (por fuera de Q1 − 1,5·IQR o "
        "Q3 + 1,5·IQR) y el puntaje z robusto, que mide la distancia a la mediana en unidades de la desviación absoluta "
        "mediana (MAD):")
    I.formula("z robusto = 0,6745 · (valor − mediana) / MAD")
    I.p(f"La {I.sig()} lista los valores atípicos identificados y el criterio que los marcó.")
    out = d["out"].copy()
    out = out[out["Variable"].astype(str).str.upper() != "NINGUNO"].copy()  # filas de control sin atípicos
    out["crit"] = np.where((out["es_IQR"] == 1) & (out["es_z"] == 1), "IQR y z", np.where(out["es_IQR"] == 1, "IQR", np.where(out["es_z"] == 1, "z", "estructural")))
    nombres_var = {"Recaudo_Domicilio": "Recaudo domicilio", "Recaudo_Origen_Antes": "Recaudo origen", "Fuga_Neta": "Fuga neta",
                   "Presupuesto_Legal": "Presupuesto legal", "Target_Inversion": "Asignación 50/50", "Produccion_EVAS": "Producción total",
                   "Produccion_Frutas": "Producción frutas", "Produccion_Hortalizas": "Producción hortalizas", "Area_EVAS": "Área total",
                   "Area_Frutas": "Área frutas", "Area_Hortalizas": "Área hortalizas", "Volumen_SIPSA_Total": "Volumen SIPSA",
                   "SIPSA_Frutas": "SIPSA frutas", "SIPSA_Hortalizas": "SIPSA hortalizas", "Productores_2026": "Productores última vigencia",
                   "Productores_Prom": "Productores promedio", "Productores_Tendencia": "Tendencia productores",
                   "Presupuesto_Equidad": "Presupuesto equidad", "Indice_Equidad": "Índice de equidad"}
    filas = [[depto(r.Departamento), nombres_var.get(r.Variable, r.Variable), num(r.Valor, 2), num(r.Limite_Superior, 2),
              num(r.z_robusto, 2), r.crit] for r in out.itertuples()]
    I.caption(f"Valores atípicos identificados ({len(out)} casos)")
    I.tabla(["Departamento", "Variable", "Valor", "Límite superior IQR", "z robusto", "Criterio"], filas,
            [3.4, 3.6, 3.2, 3.2, 1.6, 2], tam=7.5, alinear=["l", "l", "r", "r", "r", "c"])
    I.fuente("Cálculo Unidad Técnica ASOHOFRUCOL (paso 1: detección de valores atípicos).")

    ds = d["ds"].sort_values("Volumen_SIPSA_Total", ascending=False)  # de mayor a menor por SIPSA total
    pesos_fh = a.set_index("Departamento")[["Peso_Frutas", "Peso_Hortalizas"]].reindex(ds["Departamento"])
    sip = ds["SIPSA_Frutas"] + ds["SIPSA_Hortalizas"]
    peso_sipsa = np.where(sip > 0, ds["SIPSA_Frutas"] / sip.where(sip > 0, 1), np.nan)
    filas = []
    for r, pf_prod, pf_sip, pf_fin, ph_fin in zip(ds.itertuples(), pct_col(pesos_fh["Peso_Frutas"]),
                                                   [("-" if np.isnan(x) else f"{x * 100:.1f}".replace(".", ",")) for x in peso_sipsa],
                                                   pct_col(pesos_fh["Peso_Frutas"]), pct_col(pesos_fh["Peso_Hortalizas"])):
        filas.append([depto(r.Departamento), num(r.Produccion_Frutas, 0), num(r.Produccion_Hortalizas, 0), pf_prod,
                      num(r.SIPSA_Frutas, 0), num(r.SIPSA_Hortalizas, 0), pf_sip, pf_fin, ph_fin])
    I.p(f"La {I.sig()} muestra, para cada departamento, la producción de frutas y de hortalizas según las "
        "Evaluaciones Agropecuarias y el abastecimiento de cada línea según el SIPSA, con la participación de las frutas "
        "en cada fuente. El peso final de frutas y de hortalizas del departamento se calcula con la producción: es la "
        "producción de frutas, o de hortalizas, dividida por la producción total de las dos líneas. El peso por SIPSA se "
        "presenta como referencia, porque el abastecimiento ya entra al modelo como variable propia de los dos modelos "
        "(sección 8.1) y como componente del índice de equidad, con el 25 % (sección 7).")
    I.caption("Producción EVA (UPRA, proyectada a 2027) y abastecimiento SIPSA (DANE, 2026 con corte a septiembre) por "
              "departamento, con el peso de frutas y de hortalizas")
    I.tabla(["Departamento", "Producción EVA frutas (t)", "Producción EVA hortalizas (t)", "Peso frutas en la producción (%)",
             "SIPSA frutas (t)", "SIPSA hortalizas (t)", "Peso frutas en el SIPSA (%)", "Peso final frutas (%)",
             "Peso final hortalizas (%)"], filas, [2.9, 1.9, 1.9, 1.5, 1.7, 1.7, 1.5, 1.4, 1.5], tam=7)
    I.fuente("Producción: Evaluaciones Agropecuarias Municipales (EVA, UPRA), serie 2019-2025 proyectada a 2027. "
             "Abastecimiento: SIPSA (DANE), año 2026 con corte a septiembre. Peso final = producción EVA de la línea / "
             "producción EVA total. Cálculo Unidad Técnica ASOHOFRUCOL. Ordenada de mayor a menor por el abastecimiento "
             "SIPSA total.")

    I.h2("8.2 Modelo 1: Ridge")
    I.p("Ridge es una regresión lineal que penaliza los coeficientes muy grandes. Esa penalización evita que el modelo "
        f"dependa demasiado de una sola variable cuando hay pocos datos ({N_DEPTOS_MODELO} departamentos) y muchas variables "
        "relacionadas entre sí, como área, producción y abastecimiento. Da una estimación estable y fácil de leer: cada "
        "variable suma o resta participación de forma proporcional.")
    I.formula("min  Σ (yᵢ − ŷᵢ)² + α · Σ βⱼ²        con α = 1,0")
    I.p("Donde yᵢ es el logaritmo de la participación histórica del departamento i, ŷᵢ su estimación, βⱼ los "
        "coeficientes de las variables y α el nivel de penalización. Se modela en logaritmo para acercar la escala de los "
        f"departamentos pequeños y grandes. Resultado frente al histórico de inversión: R² = {num(mr['R2'], 3)} y "
        f"correlación de Spearman = {num(mr['Spearman'], 3)}.")
    I.p("Las columnas de las tablas de resultados se leen así: participación histórica es la participación que ha "
        "alcanzado el departamento en la inversión ejecutada del Fondo, fruto del trabajo de varias vigencias; estimación "
        "es lo que predice el modelo sin haber visto ese departamento; error absoluto es la distancia entre ambas, en "
        "puntos porcentuales, y razón es la estimación dividida por la participación histórica (1 indica coincidencia, más "
        "de 1 que el modelo asigna más y menos de 1 que asigna menos). Las participaciones se expresan en porcentaje. "
        f"La {I.sig()} presenta los resultados del modelo Ridge.")

    def filas_modelo(df):
        df = df.sort_values("share_predicha_reescalada", ascending=False)
        cols = zip(pct_col(df["share_real"]), pct_col(df["share_predicha_reescalada"]), pct_col(df["error_abs"]))
        return [[depto(r.Departamento), sr, sp, er, num(r.ratio_pred_real, 3)]
                for r, (sr, sp, er) in zip(df.itertuples(), cols)]
    filas = filas_modelo(d["ridge"])
    I.caption("Resultados del modelo Ridge por departamento")
    I.tabla(["Departamento", "Participación histórica (%)", "Estimación Ridge (%)", "Error absoluto (p. p.)",
             "Razón estimación / histórica"], filas, [4.4, 2.9, 2.9, 2.9, 2.9], tam=8, gris_col=2)
    I.fuente("Cálculo Unidad Técnica ASOHOFRUCOL (paso 2: validación LOOCV de Ridge). Ordenada de mayor a menor por la estimación "
             "Ridge; el tono de gris más oscuro indica mayor valor.")

    I.h2("8.3 Modelo 2: Random Forest")
    I.p("Random Forest combina 500 árboles de decisión. Cada árbol aprende reglas del tipo «si la producción supera "
        "cierto nivel y hay muchos productores, la participación es mayor», a partir de una muestra distinta de los datos, "
        "y la estimación final es el promedio de todos los árboles. Capta relaciones que no son lineales y umbrales que "
        "Ridge no ve. Para que no memorice casos aislados, cada árbol tiene una profundidad máxima de 5 niveles y cada hoja "
        f"al menos 5 departamentos. Resultado frente al histórico de inversión: R² = {num(mf['R2'], 3)} y correlación "
        f"de Spearman = {num(mf['Spearman'], 3)}. La {I.sig()} presenta sus resultados por departamento.")
    filas = filas_modelo(d["rf"])
    I.caption("Resultados del modelo Random Forest por departamento")
    I.tabla(["Departamento", "Participación histórica (%)", "Estimación Random Forest (%)", "Error absoluto (p. p.)",
             "Razón estimación / histórica"], filas, [4.4, 2.9, 2.9, 2.9, 2.9], tam=8, gris_col=2)
    I.fuente("Cálculo Unidad Técnica ASOHOFRUCOL (paso 3: validación LOOCV de Random Forest). Ordenada de mayor a menor por la estimación "
             "Random Forest; el tono de gris más oscuro indica mayor valor.")
    imp = d["imp"].head(6)
    etiquetas = {"log_Productores_Prom": "Productores promedio 2017-2026", "log_Productores_2026": "Productores última vigencia",
                 "log_Produccion_Hortalizas": "Producción de hortalizas", "winsor_Productores_Tendencia": "Tendencia de productores",
                 "log_Recaudo_Domicilio": "Recaudo domicilio", "log_SIPSA_Hortalizas": "Abastecimiento de hortalizas",
                 "log_Area_Hortalizas": "Área de hortalizas", "log_Presupuesto_Legal": "Presupuesto legal",
                 "log_Produccion_EVAS": "Producción total", "log_Volumen_SIPSA_Total": "Volumen SIPSA"}
    I.p("La importancia por permutación mide cuánto empeora el modelo si se desordenan los valores de una variable. "
        f"Las variables que más pesan son las de cobertura del Fondo, como muestra la {I.sig()}:")
    I.caption("Variables con mayor importancia en el modelo Random Forest")
    I.tabla(["Variable", "Importancia"], [[etiquetas.get(r.Variable, r.Variable), num(r.Importancia_Permutacion, 3)]
                                          for r in imp.itertuples()], [11, 5], tam=9)
    I.fuente("Cálculo Unidad Técnica ASOHOFRUCOL (paso 3: importancia por permutación).")

    I.h2("8.4 Consenso de los dos modelos")
    I.p("La participación que usa el modelo es el promedio simple de las estimaciones de Ridge y Random Forest. Ese "
        f"promedio tiene una correlación de Pearson de {num(m4['corr_pearson_modelo_vs_real'], 3)} con la inversión histórica "
        f"(Spearman {num(m4['corr_spearman_modelo_vs_real'], 3)}), por encima de la del índice de la regla anterior "
        f"({num(m4['corr_pearson_indice_vs_real'], 3)}), y la mitad de su error medio "
        f"({num(m4['mae_modelo'] * 100, 2)} frente a {num(m4['mae_indice'] * 100, 2)} puntos porcentuales). "
        f"La {I.sig()} compara las dos estimaciones por departamento y la {I.sig(prefijo='Ilustración')} las muestra "
        "en forma gráfica.")
    cons = d["cons"].sort_values("diff_ridge_rf", ascending=False)
    filas = [[depto(r.Departamento), a_, b_, c_] for r, a_, b_, c_ in zip(
        cons.itertuples(), pct_col(cons["share_predicha_ridge"]), pct_col(cons["share_predicha_rf"]),
        pct_col(cons["diff_ridge_rf"]))]
    I.caption("Consistencia entre los dos modelos por departamento")
    I.tabla(["Departamento", "Estimación Ridge (%)", "Estimación Random Forest (%)", "Diferencia Ridge − RF (p. p.)"],
            filas, [4.6, 3.6, 3.6, 3.6], tam=8)
    I.fuente("Cálculo Unidad Técnica ASOHOFRUCOL (pasos 3 y 4: consistencia y consenso de los modelos). Ordenada de mayor a menor por la diferencia entre las dos "
             "estimaciones.")
    img = ROOT / "entregables" / "_figura_consistencia.png"
    img.parent.mkdir(parents=True, exist_ok=True)
    grafico_consistencia(d["cons"], img)
    I.caption("Participación estimada por Ridge frente a Random Forest", prefijo="Ilustración")
    I.imagen(img, 14.5)
    I.fuente("Cálculo Unidad Técnica ASOHOFRUCOL.")

    t4 = d["t4"].sort_values("share_promedio_modelos", ascending=False)
    dif = t4["delta_modelo_vs_real"].abs() * 100
    n_ad = int((t4["bandera_modelo"] == "adecuado").sum())
    t4_may = t4.assign(_d=dif).sort_values("_d", ascending=False).head(2)
    mayores = " y ".join(f"{depto(r.Departamento)} ({num(r.delta_modelo_vs_real * 100, 1)} puntos)" for r in t4_may.itertuples())
    I.p(f"La {I.sig()} compara el promedio de los dos modelos con la participación histórica de cada departamento. "
        "La columna «Lectura» indica si el promedio asigna una participación similar (adecuado, diferencia menor a 0,5 "
        f"puntos porcentuales), mayor (sobreasigna) o menor (subasigna). {n_ad} departamentos quedan en «adecuado». Donde "
        "el modelo sobreasigna o subasigna, el cambio no es fuerte: la diferencia mediana es de "
        f"{num(dif.median(), 1)} puntos porcentuales y {int((dif < 1).sum())} de los {N_DEPTOS_MODELO} departamentos están a menos de un "
        f"punto de su participación histórica. Las diferencias más amplias son las de {mayores}, dos de los departamentos "
        "de mayor tamaño, donde la meta mínima de inversión y los proyectos formulados también inciden en la asignación "
        "final."
        + (" En Antioquia, que incluye Urabá, pesa además la corrección de grandes superficies: parte del recaudo que "
           "se registraba en las sedes de las cadenas en el departamento se traslada a los departamentos de origen."
           if "Antioquia" in mayores else ""))
    filas = [[depto(r.Departamento), a_, b_, c_, e_, str(r.bandera_modelo)] for r, a_, b_, c_, e_ in zip(
        t4.itertuples(), pct_col(t4["share_ridge"]), pct_col(t4["share_rf"]), pct_col(t4["share_promedio_modelos"]),
        pct_col(t4["delta_modelo_vs_real"]))]
    I.caption("Comparación por departamento: modelos y promedio")
    I.tabla(["Departamento", "Ridge (%)", "Random Forest (%)", "Promedio modelos (%)",
             "Diferencia promedio − histórica (p. p.)", "Lectura"], filas, [3.6, 2.3, 2.5, 2.6, 2.9, 2.3], tam=8,
            alinear=["l", "r", "r", "r", "r", "c"], gris_col=3)
    I.fuente("Cálculo Unidad Técnica ASOHOFRUCOL (paso 4: contraste con el histórico). Ordenada de mayor a menor por el promedio de los modelos; el tono "
             "de gris más oscuro indica mayor valor. Lectura: «adecuado» si la diferencia es menor a 0,5 puntos porcentuales.")
    I.p("El histórico de inversión cumple el papel de ancla: refleja dónde el Fondo tiene productores atendidos, presencia "
        "institucional y capacidad de ejecución. La corrección de equidad no proviene de ese histórico, sino del índice de "
        "equidad, con el fomento territorial, la pobreza multidimensional y el desempeño institucional, y de la "
        "corrección de grandes superficies, que llevan recursos a los departamentos productores cuyo recaudo se registra "
        "en otras sedes.")

    # 9. Asignación
    I.h1("9. Asignación de la inversión 2027")
    I.p(f"Con el valor neto disponible de {mill(BOLSA_2027)}, la proyección de inversión de cada departamento tiene dos "
        "partes:")
    I.vinetas([
        f"Meta mínima de inversión: {DEF_META}, en cumplimiento de la Ley 118 de 1994. En total suma {mill(meta)}.",
        f"Asignación adicional: la inversión por encima de la meta mínima, que se distribuye con los modelos de equidad "
        f"(Ridge y Random Forest) junto con los programas sectoriales del Fondo. En total suma {mill(adic)}.",
    ])
    I.formula("Proyección de inversión 2027 = Meta mínima de inversión + Asignación adicional")
    _gs_sa = d["gs"][d["gs"]["Departamento"].astype(str).str.upper().str.contains("SAN ANDR")]
    _sa_meta = PISO_FRACCION * float(_gs_sa["Recaudo_corregido_C"].sum()) / RECAUDO_2027_TOTAL * BOLSA_2027
    I.p(f"La asignación adicional ({pesos(adic)}) es un poco mayor que la meta mínima ({pesos(meta)}). La diferencia, "
        f"{pesos(adic - meta)}, no es un error de estimación: la meta mínima se calcula sobre el recaudo de los {N_DEPTOS_MODELO} "
        "departamentos del alcance, mientras que el recaudo de San Andrés hace parte del total nacional sin recibir meta "
        f"mínima (sección 6.3). Los {pesos(_sa_meta)} que le corresponderían por meta pasan a la asignación adicional; por "
        f"eso la meta mínima queda {pesos(_sa_meta)} por debajo de la mitad del valor neto disponible y la asignación "
        "adicional, en la misma cantidad por encima.")
    e7d = e7[e7["Departamento"] != "Total"].sort_values("Proyección de inversión 2027", ascending=False)
    part = e7d["Proyección de inversión 2027"] / BOLSA_2027
    filas = [[depto(r["Departamento"]), REGION_TXT.get(r["Región"], r["Región"]), pesos(r["Valor neto disponible 2027"]),
              p_, pesos(r["Meta mínima de inversión (50 %)"]), pesos(r["Asignación adicional"]),
              pesos(r["Proyección de inversión 2027"])]
             for (_, r), p_ in zip(e7d.iterrows(), pct_col(part))]
    filas.append(["Total", "", pesos(tot7["Valor neto disponible 2027"]), "100,0", pesos(meta), pesos(adic), pesos(proy)])
    I.p(f"La {I.sig()} presenta, para cada departamento, su participación final en el valor neto disponible y las "
        "dos partes de su proyección: la meta mínima de inversión y la asignación adicional. La suma de las dos es la "
        "proyección de inversión 2027.")
    I.caption("Proyección de inversión 2027 por departamento: participación final, meta mínima y asignación adicional")
    I.tabla(["Departamento", "Región", "Valor neto disponible 2027", "Participación final (%)", "Meta mínima de inversión",
             "Asignación adicional", "Proyección de inversión 2027"], filas, [2.8, 2.7, 2.4, 1.6, 2.2, 2.2, 2.4], tam=7,
            total=True, alinear=["l", "l", "r", "r", "r", "r", "r"], gris_col=6)
    I.fuente("Modelo de reinversión FNFH 2027, Unidad Técnica ASOHOFRUCOL. Participación final = proyección de inversión / "
             "valor neto disponible total. Proyección = meta mínima + asignación adicional. Ordenada de mayor a menor por "
             "la proyección de inversión; el tono de gris más oscuro indica mayor valor.")
    I.p("La proyección de inversión no es proporcional al recaudo de cada departamento. Por encima de la meta mínima, la "
        "asignación adicional se distribuye con el índice de equidad y los modelos, que combinan producción (30 %), "
        "abastecimiento (25 %), fomento territorial (15 %), pobreza multidimensional (15 %) y desempeño institucional "
        "(15 %). A esto se suma la corrección de grandes superficies, que traslada al departamento de origen parte del "
        "recaudo que antes se registraba en la sede fiscal de las cadenas. Por eso, una vez el modelo hace la asignación, "
        "algunos departamentos ganan participación frente a su valor neto disponible y otros la pierden: un departamento "
        "con un recaudo alto puede recibir proporcionalmente menos si parte de ese recaudo corresponde a productos que "
        "vienen de otras regiones, y un departamento productor con poco recaudo registrado puede recibir más. Esa "
        "diferencia no es un error del modelo, sino el resultado de aplicar los mismos criterios a todos los departamentos.")

    I.h2("9.1 Proyectos formulados y cumplimiento por región")
    cols_proy = list(e8.columns[e8.columns.get_loc("Proyección de inversión 2027") + 1:e8.columns.get_loc("Total formulado")])
    plan_val = float(tot8["Plan Nacional"]) if "Plan Nacional" in e8.columns else 0.0
    pnfh_cascada = float((a["Total_Recibido"] - a["Fitosanitario"] - a["Proyectos"]).sum())
    cortos = {"Arándanos DT-TR0020": "Arándanos", "Reservorios Valle y Antioquia": "Tanques Valle y Antioquia",
              "Tanques Cundinamarca": "Tanques Cundinamarca"}
    # Regiones (antes 9.2): definición, totales de la tabla de proyectos y cumplimiento por región
    I.p("En Colombia no existe una nomenclatura oficial ni una norma que delimite las regiones. Así lo precisó el DANE "
        "en su respuesta a una solicitud (PQRS) presentada por ASOHOFRUCOL: hay diversas agrupaciones de departamentos, "
        "por regiones naturales, por relaciones geográficas, económicas, sociales y culturales o por Regiones "
        "Administrativas y de Planeación (RAP), y cada entidad, como el Banco de la República, el Departamento Nacional "
        "de Planeación o el propio DANE, usa la suya según el alcance de su información. Por lo tanto, ASOHOFRUCOL puede "
        "adoptar su propia clasificación regional. El modelo usa la agrupación de seis regiones del DANE; conviene que la "
        "entidad evalúe cuál le resulta más útil y que todas sus áreas trabajen con la misma. La respuesta del DANE hace "
        "parte de los documentos de soporte del modelo de reinversión. "
        f"La {I.sig()} presenta los departamentos de cada región.")
    I.caption("Departamentos por región según la clasificación del DANE")
    I.tabla(["N.º", "Región", "Departamentos"], [
        ["1", "Caribe", "Atlántico, Bolívar, Cesar, Córdoba, La Guajira, Magdalena y Sucre"],
        ["2", "Pacífica", "Cauca, Chocó, Nariño y Valle del Cauca"],
        ["3", "Eje Cafetero y Antioquia", "Antioquia, Caldas, Quindío y Risaralda"],
        ["4", "Central", "Boyacá, Cundinamarca, Huila, Norte de Santander, Santander y Tolima"],
        ["5", "Llanos / Orinoquía", "Arauca, Casanare y Meta"],
        ["6", "Amazonía", "Caquetá y Putumayo"],
    ], [1.2, 4.2, 10.6], tam=8.5, alinear=["c", "l", "l"])
    I.fuente("DANE, regionalización para la toma de decisiones territoriales. DANE, Dirección de Síntesis y Cuentas "
             "Nacionales (2026), respuesta a PQRS sobre la clasificación regional, radicado 202610035454 del 26 de mayo "
             "de 2026.")
    I.p(f"Los proyectos de inversión formulados para 2027 suman {mill(formulado)}. La {I.sig()} resume, en el total nacional, la meta mínima de inversión, la proyección de inversión, "
        "cada proyecto formulado y el valor disponible para invertir.")
    I.p("Para la formulación de los proyectos se toman como referencia los resultados preliminares del modelo de "
        "inversión, desagregados por región y departamento, así como otras variables técnicas y normativas relevantes, "
        "entre ellas la normatividad aplicable, los corredores de riesgo fitosanitario y la cobertura territorial prevista "
        "para cada intervención.")
    I.p("Con base en estos elementos, se realiza para cada proyecto la estimación de la programación de inversión por "
        "departamento, considerando criterios como el número de productores beneficiarios, el área proyectada de "
        "intervención, los antecedentes de inversión por departamento y el alcance territorial de las actividades "
        "propuestas.")
    filas = [["Meta mínima de inversión (50 %)", pesos(tot8["Meta mínima de inversión (50 %)"])],
             ["Proyección de inversión 2027", pesos(tot8["Proyección de inversión 2027"])]]
    filas += [[cortos.get(c, c), pesos(tot8[c])] for c in cols_proy]
    filas += [["Total formulado", pesos(tot8["Total formulado"])],
              ["Valor disponible para invertir (proyección − total formulado)", pesos(tot8["Por formular (resta directa)"])]]
    I.caption("Proyección de inversión 2027 frente a los proyectos de inversión formulados: total nacional")
    I.tabla(["Concepto", "Valor"], filas, [11, 5], tam=9, alinear=["l", "r"])
    I.fuente(f"Modelo de reinversión FNFH 2027; proyectos de inversión 2027 ({PROYECTOS_FORMULADOS_PATH.name}). El detalle "
             "por departamento está en la tabla de proyectos formulados de esta sección.")
    e8r_ord = pd.concat([e8r[e8r["Región"] != "Total"].sort_values("Meta mínima de inversión (50 %)", ascending=False),
                         e8r[e8r["Región"] == "Total"]], ignore_index=True)
    _par = I.p("Con esos proyectos, todas las regiones cumplen el 100 % de su meta mínima de inversión, como muestra "
               f"la {I.sig()}.")
    for _r in _par.runs:
        _r.bold = True
        _r.underline = True
    filas = [[REGION_TXT.get(r["Región"], r["Región"]), pesos(r["Meta mínima de inversión (50 %)"]),
              pesos(r["Total formulado"]), f"{r['Cumplimiento meta mínima'] * 100:.0f} %"] for _, r in e8r_ord.iterrows()]
    I.caption("Meta mínima, proyectos formulados y cumplimiento por región")
    I.tabla(["Región", "Meta mínima de inversión", "Total formulado", "Cumplimiento meta mínima de inversión"],
            filas, [5.2, 3.8, 3.8, 3.2], tam=8.5, total=True)
    I.fuente("Modelo de reinversión FNFH 2027. El cumplimiento compara lo formulado con la meta mínima (máximo 100 %).")
    I.p("La Ley 118 de 1994 exige que la reinversión mínima se cumpla por región, y esa exigencia se cumple como muestra "
        f"la {I.sig(0)}. **El detalle por departamento que sigue no es un requisito de la ley:** se presenta como una "
        "oportunidad de mejora, con mayor nivel de detalle, para orientar mejor los recursos del FNFH hacia sus "
        "productores y, en general, hacia el subsector hortifrutícola del país. "
        f"La {I.sig()} compara la proyección de cada departamento con los proyectos de inversión formulados.")
    I.p("Con los proyectos formulados, algunos departamentos conservan un valor disponible para invertir, que se detalla en "
        "la nota de esa tabla. Para la formulación de proyectos en los departamentos que cuenten con disponibilidad de "
        "recursos para inversión, se tendrán en cuenta criterios como la alineación con el Plan Estratégico del FNFH, la "
        "normatividad aplicable, los lineamientos establecidos en el contrato de administración del Fondo y las "
        "posibilidades de cofinanciación con entidades territoriales u otras fuentes de financiación.")
    I.seccion(True)

    def cifra(v):
        v = float(v)
        return "-" if abs(v) < 0.5 else num(v, 0)
    # Tablas 20 y 21: de mayor a menor por el total formulado; la fila Total va al final
    e8_ord = pd.concat([e8[e8["Departamento"] != "Total"].sort_values("Total formulado", ascending=False),
                        e8[e8["Departamento"] == "Total"]], ignore_index=True)
    filas = []
    for _, r in e8_ord.iterrows():
        filas.append([depto(r["Departamento"]), cifra(r["Meta mínima de inversión (50 %)"]), cifra(r["Proyección de inversión 2027"])]
                     + [cifra(r[c]) for c in cols_proy]
                     + [cifra(r["Total formulado"])])
    n_num = 2 + len(cols_proy) + 1
    ancho = round((24.8 - 2.4) / n_num, 2)
    I.caption("Proyección de inversión 2027 por departamento frente a los proyectos formulados")
    I.tabla(["Departamento", "Meta mínima", "Proyección 2027"] + [cortos.get(c, c) for c in cols_proy]
            + ["Total formulado"],
            filas, [2.4] + [ancho] * n_num, tam=6, total=True, gris_col=3 + len(cols_proy))
    I.fuente(f"Modelo de reinversión FNFH 2027; proyectos de inversión 2027 ({PROYECTOS_FORMULADOS_PATH.name}). Cifras en "
             "pesos. Antioquia incluye Urabá. Ordenada de mayor a menor por el total formulado; el tono de gris más "
             "oscuro indica mayor valor.")
    _pend = e8[(e8["Departamento"] != "Total") & (e8["Por formular (resta directa)"] > 0.5)]
    _pend = _pend.sort_values("Por formular (resta directa)", ascending=False)
    _lista = [f"{depto(r_['Departamento'])} ({mill(r_['Por formular (resta directa)'])})" for _, r_ in _pend.iterrows()]
    _txt = (", ".join(_lista[:-1]) + " y " + _lista[-1]) if len(_lista) > 1 else "".join(_lista)
    I.p(f"Nota: con los proyectos formulados queda un valor disponible para invertir de {mill(pend)}, que corresponde a "
        f"{_txt}. En los demás departamentos los proyectos formulados cubren toda su proyección de inversión. El "
        "histórico de inversión es una referencia para el modelo y no un mandato: el modelo se recalibra en cada vigencia "
        "con la inversión ejecutada, de modo que los resultados de cada territorio se incorporan en las asignaciones "
        "siguientes.", tam=8)
    I.seccion(False)

    if "Posible inversión en frutas" in e8.columns:
        I.p("La proyección de cada departamento se puede orientar entre frutas y hortalizas según la participación de "
            "cada línea en su recaudo en origen. Es una referencia para la formulación de proyectos y no un monto "
            "obligatorio por línea: **la reinversión se entrega y se verifica por región, no por grupo de frutas o de "
            "hortalizas.** Sin embargo, el Fondo adelanta estrategias para acercarse a estos montos por línea, y por eso "
            "el modelo hace el análisis con las dos separaciones, como se explicó en la sección 5, donde la producción, "
            "el área, el abastecimiento y el recaudo en origen se separan en frutas y en hortalizas. "
            f"La {I.sig()} presenta ese cálculo por departamento.")
        filas = []
        for _, r in e8_ord.iterrows():
            filas.append([depto(r["Departamento"]), pesos(r["Proyección de inversión 2027"]), pesos(r["Total formulado"]),
                          f"{r['Share frutas'] * 100:.1f} %".replace(".", ","),
                          f"{r['Share hortalizas'] * 100:.1f} %".replace(".", ","),
                          pesos(r["Posible inversión en frutas"]), pesos(r["Posible inversión en hortalizas"])])
        I.caption("Posible inversión en frutas y en hortalizas por departamento")
        I.tabla(["Departamento", "Proyección 2027", "Total formulado", "Share frutas",
                 "Share hortalizas", "Posible inversión en frutas", "Posible inversión en hortalizas"], filas,
                [3.0, 2.5, 2.5, 1.4, 1.6, 2.6, 2.6], tam=6.5, total=True, gris_col=2)
        I.fuente("Modelo de reinversión FNFH 2027. Share por recaudo en origen 2027 de frutas y hortalizas. Valores "
                 "orientativos, no mandatorios. Ordenada de mayor a menor por el total formulado; el tono de gris más "
                 "oscuro indica mayor valor.")


    # 10. Validación
    I.h1("10. Validación y reproducibilidad")
    I.p("Cada ejecución del modelo corre 29 pasos en orden, desde la verificación de la corrección de grandes superficies "
        "hasta las tablas de presentación, y deja registro de cada uno: qué archivos produjo, una vista de sus tablas y si "
        "los resultados cambiaron frente a la ejecución anterior. Al final se ejecutan 17 pruebas automáticas que "
        "confirman, entre otras cosas, que:")
    I.vinetas([
        f"el modelo trabaja con los {N_DEPTOS_MODELO} departamentos;",
        "las participaciones suman 1 y las estimaciones de los modelos son positivas;",
        "lo asignado suma exactamente el valor neto disponible;",
        "ningún departamento recibe menos de su meta mínima de inversión;",
        "ningún rubro es negativo y la distribución cierra en cada departamento.",
    ])
    I.p("Las fuentes originales no se modifican: cuando cambia un dato se agrega una versión nueva del archivo, de modo "
        "que cualquier resultado se puede reproducir y rastrear hasta su fuente.")

    # 11. Enlaces
    I.h1("11. Enlaces de consulta")
    I.p(f"La {I.sig()} reúne los enlaces de consulta del modelo de reinversión.")
    I.caption("Recursos del modelo de reinversión 2027")
    t = I.tabla(["Recurso", "Enlace"], [[r, txt] for r, txt, _ in ENLACES], [6, 10], tam=8, alinear=["l", "l"])
    for i, (_, txt, url) in enumerate(ENLACES, 1):
        celda = t.rows[i].cells[1]
        celda.text = ""
        hipervinculo(celda.paragraphs[0], txt, url, tam=8)

    # 12. Glosario
    I.h1("12. Glosario")
    glosario = [
        ("Abastecimiento SIPSA", "Toneladas de frutas y hortalizas que entran a los mercados mayoristas, según el Sistema de Información de Precios y Abastecimiento del Sector Agropecuario (DANE)."),
        ("Asignación adicional", "Inversión que recibe un departamento por encima de su meta mínima, distribuida con los modelos de equidad y los programas sectoriales."),
        ("Correlación de Pearson", "Mide qué tan alineados están dos conjuntos de valores en forma lineal; va de −1 a 1."),
        ("Correlación de Spearman", "Mide si dos conjuntos de valores ordenan igual a los departamentos, aunque la relación no sea lineal."),
        ("Desempeño institucional", "Medición de la capacidad de gestión de las entidades territoriales. En el índice premia la capacidad de ejecutar la inversión."),
        ("EVA", "Evaluaciones Agropecuarias Municipales: fuente oficial de área sembrada y producción por departamento."),
        ("Fomento territorial (fuga)", "Componente del índice que reconoce a los departamentos cuya producción genera más recaudo del que se registra pagado en ellos."),
        ("Fuga neta", "Diferencia entre el recaudo domicilio y el recaudo origen de un departamento."),
        ("Gini", "Indicador de concentración de una distribución; más bajo significa un reparto más equilibrado."),
        ("Grandes superficies (GS)", "Cadenas de supermercados que pagan la cuota de fomento desde su sede corporativa."),
        ("Histórico de inversión", "Participación promedio de cada departamento en la inversión del FNFH entre 2017 y 2026, según los modelos de inversión aprobados por el MADR."),
        ("Importancia por permutación", "Cuánto empeora el modelo si se desordenan los valores de una variable; indica qué variables pesan más."),
        ("Índice de equidad", "Indicador de 0 a 1 que combina producción, abastecimiento, fomento territorial, pobreza y desempeño institucional."),
        ("IPM", "Índice de Pobreza Multidimensional del DANE: porcentaje de personas con privaciones en educación, salud, trabajo, vivienda y niñez."),
        ("IQR (rango intercuartílico)", "Distancia entre el primer cuartil (Q1) y el tercer cuartil (Q3); se usa para detectar valores atípicos."),
        ("Logaritmo", "Transformación que acerca la escala de valores muy grandes y muy pequeños para que sean comparables."),
        ("LOOCV", "Validación dejando uno por fuera: cada departamento se estima con un modelo entrenado solo con los demás."),
        ("MAD", "Desviación absoluta mediana: medida de dispersión que no se afecta por valores extremos."),
        ("MAE", "Error absoluto medio: diferencia promedio entre lo estimado y la participación histórica."),
        ("MCO (mínimos cuadrados ordinarios)", "Método para ajustar una línea de tendencia que minimiza la suma de los errores al cuadrado."),
        ("Meta mínima de inversión", f"Inversión mínima que debe recibir cada departamento: {DEF_META} (Ley 118 de 1994, artículo 8)."),
        ("Participación (share)", f"Porcentaje que corresponde a cada departamento; la suma de los {N_DEPTOS_MODELO} departamentos es 1."),
        ("Pendiente por formular", "Parte de la proyección de inversión que aún no tiene proyectos (proyección menos proyectos formulados); su detalle por departamento está en la nota de la tabla de proyectos formulados."),
        ("Plan Nacional", "Recursos del FNFH que se ejecutan mediante la formulación de proyectos en los departamentos."),
        ("Proyección de inversión 2027", "Inversión que el modelo asigna a cada departamento: meta mínima más asignación adicional."),
        ("R²", "Proporción de la variación que explica un modelo; va de 0 a 1."),
        ("Random Forest", "Modelo que combina muchos árboles de decisión, cada uno con reglas aprendidas de una muestra distinta de los datos, y promedia sus estimaciones."),
        ("Recaudo domicilio", "Recaudo registrado en el departamento donde está la sede fiscal de quien paga la cuota."),
        ("Recaudo origen", "Recaudo atribuido al departamento donde se produjo lo comercializado."),
        ("Regularización", "Penalización que evita que un modelo dependa demasiado de pocas variables."),
        ("Ridge", "Regresión lineal con regularización: estima la participación como una suma ponderada de variables, sin permitir coeficientes extremos."),
        ("Valor neto disponible", "Recursos del FNFH disponibles para inversión: meta de recaudo más otros ingresos y superávit, menos gastos de inversión, funcionamiento y cuota de administración, y menos la reserva que no se reinvierte."),
        ("Winsorización", "Recorte de los valores extremos a un límite razonable, sin eliminar la observación."),
        ("z robusto", "Distancia de un valor a la mediana medida en unidades de MAD; valores mayores a 3 se consideran atípicos."),
    ]
    I._ultimo_titulo = "Glosario"
    I.tabla(["Término", "Definición"], glosario, [4.4, 11.6], tam=8.5, alinear=["l", "l"])
    return I


def main() -> int:
    ap = argparse.ArgumentParser()
    insumos = ROOT / "docs" / "historicos" / "insumos_word"  # copias fijas desde el 10-dic-2026
    ap.add_argument("--informe-anterior", default=str(insumos / "informe_anterior_tablas_historicas.docx"))
    ap.add_argument("--imagen-ley", default=str(insumos / "imagen_ley_118_art8.png"))
    ap.add_argument("--salida", default=str(SALIDA))
    a = ap.parse_args()
    d = cargar(Path(a.informe_anterior))
    I = construir(d, Path(a.imagen_ley) if a.imagen_ley else None)
    I.guardar(Path(a.salida))
    xl = Path(a.salida).with_name(Path(a.salida).stem.replace("Informe_", "Tablas_informe_") + ".xlsx")
    I.guardar_excel(xl)
    print(f"Informe: {a.salida}  ({I.n_tabla} tablas, {I.n_fig} ilustraciones)")
    print(f"Excel de tablas: {xl}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
