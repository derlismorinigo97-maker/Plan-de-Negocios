# -*- coding: utf-8 -*-
"""Presentación Ecostar con el formato exacto del resumen ejecutivo al CEO (PowerPoint, Arial, 960x540 pt).
Uso: python3 generar.py RV4.xlsx salida.pptx"""
import sys
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree
from openpyxl import load_workbook

TEAL, NAVY, GRAY, INK = "006C64", "132B41", "4B6270", "223C4D"
MINT, RULE, ZEBRA, HL, RED, PRULE, WHITE = "A7DACE", "D4E0E3", "F4F7F8", "EAF4F1", "FF0000", "456071", "FFFFFF"
FONT = "Arial"
FOOT = "Plan de Negocios e Informe Ejecutivo de Ecostar al 30/11/2026 · Revisión RV4"

prs = Presentation()
prs.slide_width, prs.slide_height = Pt(960), Pt(540)
BLANK = prs.slide_layouts[6]


def rgb(h): return RGBColor.from_string(h)


def rect(s, x, y, w, h, color):
    sh = s.shapes.add_shape(1, Pt(x), Pt(y), Pt(w), Pt(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = rgb(color); sh.line.fill.background()
    st = sh._element.find(qn('p:style'))
    if st is not None: sh._element.remove(st)
    return sh


def text(s, x, y, w, h, paras, size=16, color=INK, bold=False, align="l", anchor="t", spacing=None):
    """paras: str | list de párrafos; cada párrafo: str | list de (texto, {size,color,bold})."""
    tb = s.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE}[anchor]
    if isinstance(paras, str): paras = [paras]
    for i, p in enumerate(paras):
        par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        par.alignment = {"l": PP_ALIGN.LEFT, "r": PP_ALIGN.RIGHT, "c": PP_ALIGN.CENTER}[align]
        if spacing: par.line_spacing = spacing
        runs = [(p, {})] if isinstance(p, str) else p
        for t, st in runs:
            r = par.add_run(); r.text = t
            f = r.font; f.name = FONT; f.size = Pt(st.get("size", size)); f.bold = st.get("bold", bold)
            f.color.rgb = rgb(st.get("color", color))
    return tb


def chrome(s, n, org="CIE S.A.  /  MAQUILA ECOSTAR"):
    rect(s, 0, 0, 960, 6, TEAL)
    text(s, 46.5, 24.5, 600, 16, org, 12, TEAL, True)
    text(s, 613.5, 25.5, 300, 14, "CONFIDENCIAL · USO INTERNO", 10, GRAY, align="r")
    rect(s, 46.5, 498, 867, 0.8, RULE)
    text(s, 46.5, 507.5, 700, 13, FOOT, 9.5, GRAY)
    text(s, 853.5, 507.5, 60, 13, str(n), 10, GRAY, align="r")


def title(s, t, sub):
    text(s, 46.5, 51.5, 867, 40, t, 32, NAVY, True)
    text(s, 46.5, 97.5, 867, 24, sub, 18, GRAY)


def section(s, x, y, w, t):
    text(s, x, y, w, 22, t, 18, NAVY, True)
    rect(s, x, y + 26.1, w, 0.8, RULE)


def _border(cell, color=WHITE, w=0.75):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for old in tcPr.findall(qn(tag)): tcPr.remove(old)
        ln = etree.SubElement(tcPr, qn(tag), w=str(int(w * 12700)), cap="flat", cmpd="sng", algn="ctr")
        sf = etree.SubElement(ln, qn("a:solidFill")); etree.SubElement(sf, qn("a:srgbClr"), val=color)
        etree.SubElement(ln, qn("a:prstDash"), val="solid")
    # los bordes deben ir antes del relleno en el esquema
    fill = tcPr.find(qn("a:solidFill"))
    if fill is not None:
        tcPr.remove(fill); tcPr.append(fill)


def table(s, x, y, widths, rowh, rows, pad=8.3):
    """rows: lista de dict(cells=[...], fill=hex o lista, color=hex o lista, bold=bool o lista, size, merge)."""
    n, m = len(rows), len(widths)
    gs = s.shapes.add_table(n, m, Pt(x), Pt(y), Pt(sum(widths)), Pt(rowh * n))
    tbl = gs.table
    tblPr = tbl._tbl.tblPr
    for a in ("firstRow", "bandRow"): tblPr.set(a, "0")
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is not None: tblPr.remove(sid)
    for j, w in enumerate(widths): tbl.columns[j].width = Pt(w)
    for i, r in enumerate(rows):
        tbl.rows[i].height = Pt(r.get("h", rowh))
        vals = r["cells"]
        if r.get("merge"):
            tbl.cell(i, 0).merge(tbl.cell(i, m - 1))
        for j in range(m):
            c = tbl.cell(i, j)
            pick = lambda k, d: (r[k][j] if isinstance(r.get(k), list) else r.get(k, d))
            c.fill.solid(); c.fill.fore_color.rgb = rgb(pick("fill", WHITE))
            c.margin_left = c.margin_right = Pt(pad); c.margin_top = c.margin_bottom = Pt(0)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            if r.get("merge") and j > 0:
                _border(c); continue
            v = vals[j] if j < len(vals) else ""
            tf = c.text_frame; tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if (j < r.get("left", 1)) else PP_ALIGN.RIGHT
            run = p.add_run(); run.text = v
            f = run.font; f.name = FONT; f.size = Pt(r.get("size", 16)); f.bold = pick("bold", False)
            f.color.rgb = rgb(pick("color", NAVY))
            _border(c)
    return gs


# ------------------------------------------------------------------ datos del modelo (RV4)
wb = load_workbook(sys.argv[1], data_only=True)
w12 = wb["1.12 PLAN DE MEJORA"]

# ================================================================== HOJA 1
s = prs.slides.add_slide(BLANK); chrome(s, 1, "CIE S.A.  /  MAQUILA ECOSTAR  /  DICIEMBRE 2026")
title(s, "El caso base revisado proyecta utilidades desde 2028",
      "La revisión del 26 de noviembre sirve de referencia para evaluar los dos nuevos escenarios.")
section(s, 46.5, 155.4, 524.2, "Caso base en USD millones")
H, B = dict(fill=NAVY, color=WHITE, bold=True, size=13), {}
table(s, 46.5, 192.8, [185.2, 84.8, 84.8, 84.8, 84.8], 45, [
    dict(cells=["Indicador", "2026 est.", "2027", "2028", "2029"], **H),
    dict(cells=["Ventas", "0,15", "5,30", "8,52", "10,73"], fill=[WHITE] * 4 + [HL], bold=[False] * 4 + [True]),
    dict(cells=["Resultado neto", "−0,93", "−0,49", "0,27", "1,10"], fill=[ZEBRA] * 4 + [HL], bold=[False] * 4 + [True]),
])
text(s, 46.5, 351, 525, 62,
     "El modelo supone vender toda la producción. Incorpora cobro a 90 días, precio de caja 2027 +5% y costo variable de caja −5,6%.",
     17, INK)
text(s, 46.5, 422.5, 530, 40, [[("En 2028, el margen de contribución sube a 22,3% en cajas frente a 13,6% al 30/11 ", dict(color=RED, bold=True)),
                                ("y se mantiene en 44,4% en gabinetes.", dict(color=NAVY, bold=True))]], 15.5)
rect(s, 600, 153, 313.5, 273.8, NAVY)
text(s, 621.8, 171.5, 280, 22, "Rentabilidad del caso base", 18, WHITE, True)
text(s, 621.8, 207.5, 280, 48, "USD 8,53 M", 40, MINT, True)
text(s, 621.8, 262, 280, 18, "VAN a una tasa de corte de 9,28%", 15, WHITE)
rect(s, 621.8, 298.5, 268.5, 0.8, PRULE)
text(s, 621.8, 315.5, 130, 32, "32,24%", 27, WHITE, True)
text(s, 759.1, 315.5, 140, 32, "6,0 años", 27, WHITE, True)
text(s, 621.8, 355, 130, 50, "TIR del proyecto", 13, MINT)
text(s, 759.1, 355, 140, 50, ["Recuperación", "descontada", "durante el 7.º año"], 13, MINT)

# ================================================================== HOJA 2
s = prs.slides.add_slide(BLANK); chrome(s, 2)
title(s, "Costos de operación y exposición de CIE",
      "El costo mensual promedio proyectado para 2027 es de USD 134.019, incluidos los gastos financieros.")
section(s, 46.5, 151, 523.5, "Costos seleccionados de Ecostar en USD")
w = [235.5, 96, 96, 96]
table(s, 46.5, 186.8, w, 33, [
    dict(cells=["Concepto", "2026 est.", "2027", "2028"], **H),
    dict(cells=["Nómina directa e indirecta", "185.047", "646.493", "748.537"], fill=WHITE),
    dict(cells=["Costos fijos de producción", "168.592", "300.598", "314.628"], fill=ZEBRA),
    dict(cells=["Costos fijos de administración", "43.661", "110.077", "113.151"], fill=WHITE),
    dict(cells=["Gastos financieros", "180.922", "551.063", "620.196"], fill=ZEBRA, color=RED),
    dict(cells=["Total del período", "578.222", "1.608.232", "1.796.511"], fill=HL, bold=True),
    dict(cells=["Promedio mensual", "72.278", "134.019", "149.709"], fill=HL, bold=True),
])
text(s, 46.5, 431.5, 530, 36, "2026 considera ocho meses de producción. Las cifras excluyen materia prima, insumos, logística de importación y otros costos de producción.", 14, GRAY)
section(s, 596.3, 151, 317.2, "Financiamiento y liquidez")
text(s, 596.3, 188, 317, 34, "USD 3,00 M", 29, TEAL, True)
text(s, 596.3, 226, 317, 40, "Préstamo vigente financiado íntegramente por CIE.", 16, INK)
rect(s, 596.2, 273, 317.2, 0.8, RULE)
text(s, 596.3, 286, 317, 30, "USD 5,78 M", 25, NAVY, True)
text(s, 596.3, 321, 317, 40, "Déficit máximo proyectado antes de financiamiento en agosto de 2027.", 16, INK)
rect(s, 596.2, 372, 317.2, 0.8, RULE)
text(s, 596.3, 383.5, 317, 20, "Cobertura de deuda por flujo operativo", 15.5, RED, True)
text(s, 596.3, 409.5, 317, 40, "Recién 0,88× en 2029 y 1,29× en 2030 frente a una referencia de 1,20×.", 15, RED)

# ================================================================== HOJA 3
s = prs.slides.add_slide(BLANK); chrome(s, 3)
title(s, "Dos escenarios para reevaluar Ecostar",
      "Solo el escenario 2, con más aporte de los socios, cumple cobertura y endeudamiento.")
for x, tag, ttl, body, res in [
    (46.5, "Escenario 1", "Mejora operativa y comercial",
     "Precio de cajas +25% en 2027 (baja hasta +9% en 2035) y cobro en 60 días para liberar capital de trabajo.",
     "Cobertura 2028: 1,05× · Endeudamiento 2027: 96%"),
    (490.5, "Escenario 2", "Mejora operativa con más capital",
     "Mismos supuestos del escenario 1 y aporte de los socios de USD 2,0 M en enero de 2027 para reducir deuda.",
     "Cobertura 2028: 1,29× · Endeudamiento 2027: 57%")]:
    rect(s, x, 140.2, 423, 133.5, HL)
    text(s, x + 14.3, 150.5, 395, 16, tag, 13, TEAL, True)
    text(s, x + 14.3, 171, 395, 26, ttl, 21, NAVY, True)
    text(s, x + 14.3, 204, 395, 40, body, 15.5, INK)
    text(s, x + 14.3, 246, 395, 20, res, 15.5, RED if x < 100 else TEAL, True)
text(s, 46.5, 288, 867, 40, "El aporte de USD 2,0 M por sí solo baja la deuda/capital de 31,0× a 1,82× en 2027, reduce los intereses 2026–2035 de USD 2,41 M a 1,22 M y cancela la deuda en 2031 (hoja 4).", 16, NAVY, True)
rect(s, 46.5, 337.5, 867, 0.8, RULE)
text(s, 46.5, 350.5, 420, 22, "Independencia de CIE en enero de 2027", 18, NAVY, True)
text(s, 490.6, 350.5, 420, 22, "Responsable de la operación", 18, NAVY, True)
text(s, 46.5, 380.5, 400, 60, "Organizar la operación de la maquila de forma independiente y verificar cómo se atenderá el préstamo vigente de CIE si el negocio no arranca como se espera.", 15.5, INK)
text(s, 490.6, 380.5, 420, 60, "Designar a una persona con experiencia dirigiendo un negocio y con responsabilidad por los resultados de Ecostar.", 15.5, INK)
rect(s, 46.5, 447, 867, 36.8, NAVY)
text(s, 58.5, 447, 850, 36.8, "Recomendación: aprobar el aporte de USD 2,0 M en enero de 2027, sujeto a confirmar el nuevo precio de cajas.", 16, WHITE, True, anchor="m")

# ================================================================== HOJA 4 – 1.12
s = prs.slides.add_slide(BLANK); chrome(s, 4)
title(s, "Plan de mejora: aporte de capital, cobranza y precios",
      "Simulación acumulativa de la hoja 1.12, sin modificar el modelo. DSCR en rojo: menor a 1,20×.")
COLS = range(3, 13)


def fx(v, k):
    if isinstance(v, str): return v
    if v is None or (k == "usd" and abs(v) < 0.5): return "–"
    if k == "usd": return f"{v:,.0f}".replace(",", ".")
    if k == "x":
        t = f"{abs(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return f"({t}x)" if v < 0 else f"{t}x"
    return f"{v * 100:.1f}%".replace(".", ",")


def r112(r, label, k, unit, dscr=False, bold=False, fill=WHITE, cero=None):
    vals = [w12.cell(r, c).value for c in COLS]
    if cero is not None: vals = [cero if (isinstance(v, (int, float)) and abs(v) < 1e-9) else v for v in vals]
    color = [NAVY, GRAY] + [(NAVY if not dscr else (TEAL if (isinstance(v, str) or v >= 1.2) else RED)) for v in vals]
    return dict(cells=["   " + label, unit] + [fx(v, k) for v in vals], color=color, bold=bold, fill=fill, left=2)


yrs = [str(y) for y in range(2026, 2036)]
SZ = 9.5
hdr = lambda t: dict(cells=[t, ""] + yrs, fill=NAVY, color=WHITE, bold=True, size=SZ, left=2)
sec = lambda t: dict(cells=[t] + [""] * 11, fill=HL, color=NAVY, bold=True, size=SZ, merge=True)
rows = [hdr("SUPUESTOS ANUALES"),
        dict(cells=["Aporte adicional de capital de los socios", "USD"] + [fx(w12.cell(17, c).value, "usd") for c in COLS],
             fill=[WHITE, WHITE] + ["FBF3DC"] * 10, bold=[False, False, False, True] + [False] * 8, color=[NAVY, GRAY] + [NAVY] * 10, left=2),
        dict(cells=["Aportes propuestos anteriormente (referencia)", "USD"] + [fx(w12.cell(22, c).value, "usd") if w12.cell(22, c).value else "" for c in COLS],
             color=[GRAY] * 12, left=2),
        hdr("RESUMEN – MEJORA ACUMULADA POR ESCENARIO"),
        sec("DSCR (cobertura del servicio de deuda: flujo de operación ÷ servicio de deuda)"),
        r112(25, "Actual", "x", "x", dscr=True), r112(28, "3) + Ajuste de precios", "x", "x", dscr=True, bold=True, fill=ZEBRA),
        sec("Deuda financiera al cierre"),
        r112(30, "Actual", "usd", "USD", cero="0"), r112(31, "1) + Aporte de capital", "usd", "USD", fill=ZEBRA),
        sec("Deuda financiera / capital (veces)"),
        r112(35, "Actual", "x", "x"), r112(36, "1) + Aporte de capital", "x", "x", fill=ZEBRA, cero="–"),
        sec("Ratio de endeudamiento: deuda / (deuda + capital)"),
        r112(40, "Actual", "pct", "%"), r112(41, "1) + Aporte de capital", "pct", "%", fill=ZEBRA, cero="–"),
        sec("Intereses pagados"),
        r112(45, "Actual", "usd", "USD"), r112(46, "1) + Aporte de capital", "usd", "USD", fill=ZEBRA),
        sec("Capital aportado acumulado de los socios"),
        r112(64, "Actual", "usd", "USD"), r112(65, "1) + Aporte de capital", "usd", "USD", fill=ZEBRA)]
for r in rows: r.setdefault("size", SZ)
table(s, 46.5, 134, [282, 30] + [55.5] * 10, 15, rows, pad=4)

prs.save(sys.argv[2])
print("ok")
