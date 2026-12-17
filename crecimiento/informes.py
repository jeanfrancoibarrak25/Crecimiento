"""Gráficos e informes en Word, PDF y Excel (con fórmulas vivas)."""
from __future__ import annotations

import io
from datetime import date
from xml.sax.saxutils import escape

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.ticker import FuncFormatter

from modelo import CUENTAS, METODOS, PROYECCIONES, Resultado, pct, texto_cierre, texto_conclusion

AZUL, NARANJA, VERDE, TINTA, GRIS = "#257de0", "#f47230", "#00b894", "#191919", "#666666"
COLOR_ESC = {"Promedio": AZUL, "Optimista": NARANJA, "Pesimista": VERDE}


def _ejes(ax, titulo):
    ax.set_title(titulo, loc="left", fontsize=11, color=TINTA, fontweight="bold", pad=24)
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v * 100:.1f} %"))
    ax.grid(axis="y", color="#e6e6e6", lw=0.8)
    ax.set_axisbelow(True)
    ax.tick_params(colors=GRIS, labelsize=8.5, length=0)
    for s in ("top", "right", "left"):
        ax.spines[s].set_visible(False)
    ax.spines["bottom"].set_color("#bbbbbb")


def _png(fig):
    b = io.BytesIO()
    fig.savefig(b, format="png", dpi=180, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return b.getvalue()


def grafico_extrapolacion(r: Resultado):
    x = r.extrap
    fig, ax = plt.subplots(figsize=(6.8, 3.1))
    ax.axvspan(x["Año"].iloc[-PROYECCIONES] - 0.5, x["Año"].iloc[-1] + 0.4, color="#f4f6f9", lw=0)
    ax.plot(x["Año"], x["Histórico"], color=AZUL, lw=2, marker="o", ms=5, label="Tasa g histórica")
    ax.plot(x["Año"], x["Extrapolación"], color=NARANJA, lw=2, marker="o", ms=5, label="Extrapolación ponderada")
    _ejes(ax, "Extrapolación de la tasa de crecimiento g")
    u = x.iloc[-1]
    ax.annotate(pct(u["Extrapolación"]), (u["Año"], u["Extrapolación"]), xytext=(0, 9), textcoords="offset points", ha="center", fontsize=8.5, color=TINTA)
    ax.set_xticks(x["Año"])
    ax.set_xlim(x["Año"].iloc[0] - 0.4, x["Año"].iloc[-1] + 0.4)
    if len(x) > 14:
        ax.tick_params(axis="x", labelsize=7.5)
    ax.text(x["Año"].iloc[-PROYECCIONES] - 0.4, 0.97, "Proyección", transform=ax.get_xaxis_transform(), fontsize=8, color=GRIS, va="top")
    ax.legend(loc="lower left", bbox_to_anchor=(-0.01, 0.99), ncol=2, frameon=False, fontsize=8.5)
    return _png(fig)


def grafico_terminal(r: Resultado):
    fig, ax = plt.subplots(figsize=(6.8, 2.9))
    for k, v in r.escenarios.items():
        ax.plot([0, 1], [0, v], color=COLOR_ESC[k], lw=2, marker="o", ms=5, label=k)
    # Etiquetas separadas aunque los valores queden juntos
    rango = max(abs(v) for v in r.escenarios.values()) or 1
    ant = -1e9
    for k, v in sorted(r.escenarios.items(), key=lambda t: t[1]):
        y = max(v, ant + 0.10 * rango)
        ax.text(1.03, y, f"{k}: {pct(v)}", va="center", fontsize=8.5, color=TINTA)
        ant = y
    _ejes(ax, "Proyecciones del valor terminal por escenario")
    ax.set_xticks([0, 1], ["Inicio", "Valor terminal"])
    ax.set_xlim(-0.05, 1.32)
    ax.legend(loc="lower left", bbox_to_anchor=(-0.01, 0.99), ncol=3, frameon=False, fontsize=8.5)
    return _png(fig)


# ------------------------------------------------------------ contenido común
def _contenido(r: Resultado, autor=""):
    e, v = r.entrada, r.vt
    t = r.tabla
    meta = [f"Empresa: {e.empresa}", f"Índice: {e.indice_nombre} ({e.pais_indice})",
            f"Estados financieros: {t['Año'].iloc[0]}-{t['Año'].iloc[-1]}" + (f", en {e.unidad.lower()} de {e.moneda.lower()}" if e.moneda and e.unidad else "")]
    if e.indice is not None:
        meta.append(f"Bolsa: {e.indice['Fecha'].min():%d/%m/%Y} a {e.indice['Fecha'].max():%d/%m/%Y}")
    meta += [f"Método: {METODOS[e.metodo]}", f"Fecha del informe: {date.today():%d/%m/%Y}"] + ([f"Autor: {autor}"] if autor else [])
    a0 = int(t["Año"].iloc[-1])
    b = [("titulo", ("EJEMPLO · " if e.es_demo else "") + f"Tasa de crecimiento y valor terminal de {e.empresa}"), ("meta", " · ".join(meta)),
         ("h", "1. Resultados"),
         ("tabla", (["", *[f"g{i} ({a0 + i})" for i in range(1, 6)], "gT"], [["Crecimiento", *[pct(x) for x in r.g.values()]]], None)),
         ("img", grafico_extrapolacion(r)), ("img", grafico_terminal(r)),
         ("h", "2. Análisis")]
    b += [("p", x) for x in r.analisis]
    b += [("h", "3. Costo de capital y restricción"),
          ("tabla", (["Concepto", "Valor", "Concepto", "Valor"], [
              ["Rm (mercado)", pct(v["Rm"]), "Costo de la deuda (Kd)", pct(v["Kd"])],
              ["Rf (libre de riesgo)", pct(v["Rf"]), "Tasa de impuestos", pct(v["Tax"])],
              ["Beta", f"{v['Beta']:.4f}", "WACC", pct(v["WACC"])],
              ["Ke (CAPM)", pct(v["Ke"]), "Crecimiento nominal del país", pct(v["Gnom"])],
              ["Media extrapolada", pct(v["Media"]), "Restricción (mínimo)", pct(v["Restriccion"])]], [2.2, 1, 2.2, 1])),
          ("h", "4. ROE, payout y tasa g por año"),
          ("tabla", (["Año", "ROE", "Payout", "g sin ajuste", "g usada"],
                     [[str(x["Año"]) + (" *" if x["Ajustado"] else ""), pct(x["ROE"]), pct(x["Payout"]), pct(x["g sin ajuste"]), pct(x["g"])] for _, x in t.iterrows()], None))]
    if t["Ajustado"].any():
        b.append(("nota", "* Año atípico: g se ponderó con el año normal más cercano usando 1/(1+Beta)."))
    b += [("h", "5. Regresiones"),
          ("tabla", (["Modelo", "b0", "b1", "R²", "Peso"], [[m["Modelo"], f"{m['b0']:.5f}", f"{m['b1']:.5f}", f"{m['R2']:.4f}", pct(m["Peso"], 1)] for _, m in r.modelos.iterrows()], None)),
          ("h", "6. Comparación y sensibilidad"),
          ("tabla", (["Caso", *r.g.keys()], [[x.iloc[0], *[pct(y) for y in x.iloc[1:]]] for d in (r.comparacion, r.sensibilidad.iloc[1:]) for _, x in d.iterrows()], [2.6] + [1] * 6)),
          ("h", "7. Advertencia"), ("alerta", texto_cierre(r)), ("p", f"7.1 Estado de los datos de {e.empresa}"),
          ("tabla", (["Dato", "Estado", "Detalle"], r.control, [1.7, 0.9, 4.2]))]
    if r.avisos:
        b.append(("p", "7.2 Hallazgos y efecto en el resultado"))
        b.append(("tabla", (["Nivel", "Hallazgo", "Efecto en el resultado"], [[a.nivel, f"{a.tema}. {a.detalle}", a.efecto] for a in r.avisos], [0.7, 3.4, 3.2])))
    b += [("h", "8. Conclusión"), ("p", texto_conclusion(r))]
    return b


# ------------------------------------------------------------ Word
def informe_word(r: Resultado, autor="") -> bytes:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor

    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21), Cm(29.7)
    s.left_margin = s.right_margin = Cm(2.2)
    s.top_margin = s.bottom_margin = Cm(2)
    ancho = 16.6
    est = d.styles["Normal"]
    est.font.name, est.font.size = "Calibri", Pt(11)
    est.paragraph_format.space_after = Pt(6)
    for n, t in (("Title", 20), ("Heading 1", 14)):
        x = d.styles[n]
        x.font.name, x.font.size, x.font.color.rgb = "Calibri", Pt(t), RGBColor(0x12, 0x32, 0x4F)
        rf = x.element.get_or_add_rPr().get_or_add_rFonts()
        for at in list(rf.attrib):
            del rf.attrib[at]
        for at in ("ascii", "hAnsi", "cs"):
            rf.set(qn(f"w:{at}"), "Calibri")

    def fondo(celda, hexa):
        q = OxmlElement("w:shd")
        q.set(qn("w:val"), "clear"); q.set(qn("w:color"), "auto"); q.set(qn("w:fill"), hexa)
        celda._tc.get_or_add_tcPr().append(q)

    def tabla(cab, filas, anchos):
        anchos = anchos or [1] * len(cab)
        tb = d.add_table(rows=1, cols=len(cab))
        tb.style, tb.alignment, tb.autofit = "Table Grid", WD_TABLE_ALIGNMENT.CENTER, False
        for f in [cab, *filas]:
            celdas = tb.rows[0].cells if f is cab else tb.add_row().cells
            for c, tx, w in zip(celdas, f, anchos):
                c.width = Cm(ancho * w / sum(anchos))
                p = c.paragraphs[0]
                p.paragraph_format.space_after = Pt(1)
                run = p.add_run(tx)
                run.font.size = Pt(9.5)
                if f is cab:
                    run.bold, run.font.color.rgb = True, RGBColor(255, 255, 255)
                    fondo(c, "12324F")
        for i, g in enumerate(tb._tbl.tblGrid.findall(qn("w:gridCol"))):
            g.set(qn("w:w"), str(int(ancho * anchos[i] / sum(anchos) * 567)))
        for k, fila in enumerate(tb.rows):
            pr = fila._tr.get_or_add_trPr()
            pr.append(OxmlElement("w:cantSplit"))
            if k == 0:
                pr.append(OxmlElement("w:tblHeader"))
        d.add_paragraph().paragraph_format.space_after = Pt(2)

    for tipo, x in _contenido(r, autor):
        if tipo == "titulo":
            d.add_paragraph(x, style="Title")
        elif tipo == "h":
            d.add_heading(x, 1)
        elif tipo == "p":
            p = d.add_paragraph()
            cab, sep, resto = x.partition(". ")
            if sep and len(cab) < 22:
                p.add_run(cab + ". ").bold = True
                p.add_run(resto)
            else:
                p.add_run(x)
        elif tipo in ("meta", "nota"):
            run = d.add_paragraph().add_run(x)
            run.font.size, run.font.color.rgb = Pt(9.5), RGBColor(0x55, 0x55, 0x55)
        elif tipo == "alerta":
            tb = d.add_table(rows=1, cols=1)
            tb.style = "Table Grid"
            fondo(tb.cell(0, 0), "FFF1D6")
            tb.cell(0, 0).paragraphs[0].add_run(x).bold = True
            d.add_paragraph().paragraph_format.space_after = Pt(2)
        elif tipo == "img":
            d.add_picture(io.BytesIO(x), width=Cm(15.5))
        elif tipo == "tabla":
            tabla(*x)
    d.core_properties.title = f"Tasa de crecimiento y valor terminal de {r.entrada.empresa}"
    d.core_properties.author = autor
    b = io.BytesIO()
    d.save(b)
    return b.getvalue()


# ------------------------------------------------------------ PDF
def informe_pdf(r: Resultado, autor="") -> bytes:
    from pathlib import Path

    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    fuentes = Path(matplotlib.get_data_path()) / "fonts" / "ttf"      # incluye ≤, − y ²
    pdfmetrics.registerFont(TTFont("DV", str(fuentes / "DejaVuSans.ttf")))
    pdfmetrics.registerFont(TTFont("DVB", str(fuentes / "DejaVuSans-Bold.ttf")))
    azul, ancho = colors.HexColor("#12324F"), 17 * cm
    P = lambda n, **k: ParagraphStyle(n, **{"fontName": "DV", "fontSize": 9.5, "leading": 13.5, "spaceAfter": 6, **k})
    est = {"titulo": P("t", fontName="DVB", fontSize=16, leading=20, textColor=azul), "h": P("h", fontName="DVB", fontSize=11.5, leading=15, textColor=azul, spaceBefore=8, keepWithNext=1),
           "p": P("p"), "meta": P("m", fontSize=8, leading=11, textColor=colors.HexColor("#555555")), "nota": P("n", fontSize=8, leading=11, textColor=colors.HexColor("#555555"))}
    cel, cabz = P("c", fontSize=8, leading=10.5, spaceAfter=0), P("k", fontName="DVB", fontSize=8, leading=10.5, spaceAfter=0, textColor=colors.white)
    hist = []
    for tipo, x in _contenido(r, autor):
        if tipo == "p":
            cab, sep, resto = x.partition(". ")
            hist.append(Paragraph(f"<font name='DVB'>{escape(cab)}.</font> {escape(resto)}" if sep and len(cab) < 22 else escape(x), est["p"]))
        elif tipo in est:
            hist.append(Paragraph(escape(x), est[tipo]))
        elif tipo == "alerta":
            q = Table([[Paragraph(escape(x), P("a", fontName="DVB", fontSize=9, leading=12.5, spaceAfter=0))]], colWidths=[ancho])
            q.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#FFF1D6")), ("BOX", (0, 0), (-1, -1), 0.8, colors.HexColor("#D98E04")), ("TOPPADDING", (0, 0), (-1, -1), 7), ("BOTTOMPADDING", (0, 0), (-1, -1), 7)]))
            hist += [q, Spacer(1, 8)]
        elif tipo == "img":
            w, h = ImageReader(io.BytesIO(x)).getSize()
            hist += [Image(io.BytesIO(x), 15.5 * cm, 15.5 * cm * h / w), Spacer(1, 4)]
        elif tipo == "tabla":
            cab, filas, an = x
            an = an or [1] * len(cab)
            q = Table([[Paragraph(escape(c), cabz) for c in cab]] + [[Paragraph(escape(c), cel) for c in f] for f in filas], colWidths=[ancho * a / sum(an) for a in an], repeatRows=1)
            q.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), azul), ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#BBBBBB")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                                   ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F5F8FB")]), ("TOPPADDING", (0, 0), (-1, -1), 3.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5)]))
            hist += [q, Spacer(1, 8)]

    def pie(c, doc):
        c.setFont("DV", 7.5)
        c.setFillGray(0.4)
        c.drawString(2 * cm, 1.1 * cm, r.entrada.empresa[:60])
        c.drawRightString(19 * cm, 1.1 * cm, f"Página {doc.page}")

    b = io.BytesIO()
    SimpleDocTemplate(b, pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm, topMargin=1.8 * cm, bottomMargin=1.9 * cm,
                      title=f"Tasa de crecimiento y valor terminal de {r.entrada.empresa}", author=autor).build(hist, onFirstPage=pie, onLaterPages=pie)
    return b.getvalue()


# ------------------------------------------------------------ Excel
def informe_excel(r: Resultado, autor="") -> bytes:
    """Mismas hojas que el libro base, con fórmulas (y sus valores ya calculados)."""
    import xlsxwriter
    from xlsxwriter.utility import xl_col_to_name as L

    e, v, t, m, x = r.entrada, r.vt, r.tabla, r.modelos, r.extrap
    n, N = len(t), len(x)
    bio = io.BytesIO()
    wb = xlsxwriter.Workbook(bio, {"in_memory": True, "nan_inf_to_errors": True, "default_date_format": "yyyy-mm-dd"})
    F = lambda **k: wb.add_format({"font_name": "Calibri", "font_size": 11, **k})
    tit, cab, num = F(bold=True, font_size=14, font_color="#12324F"), F(bold=True, bg_color="#12324F", font_color="white", text_wrap=True, valign="vcenter", border=1), F(num_format="#,##0", border=1)
    ent, pc, dec, txt, gen = F(num_format="#,##0", bg_color="#FFF8E1", border=1), F(num_format="0.00%", border=1), F(num_format="0.000000", border=1), F(text_wrap=True, valign="top", border=1), F(border=1)
    pcent, fec, nota, ale = F(num_format="0.00%", bg_color="#FFF8E1", border=1), F(num_format="yyyy-mm-dd"), F(italic=True, font_color="#666666", text_wrap=True, valign="top"), F(bold=True, bg_color="#FFF1D6", text_wrap=True, valign="top", border=1)
    D, I, R, V, S, A = (wb.add_worksheet(h) for h in ("Dashboard", "Información y Cálculos", "Regresión y Extrapolación", "Valor Terminal", "Sensibilidad", "Advertencias"))
    for h in (D, I, R, V, S, A):
        h.hide_gridlines(2)
    qI, qR, qV = "'Información y Cálculos'!", "'Regresión y Extrapolación'!", "'Valor Terminal'!"

    # --- Información y Cálculos: años en columnas desde B (saldo inicial) y períodos en filas
    I.set_column(0, 0, 46); I.set_column(1, n + 1, 16)
    I.write(0, 0, "Información y cálculos" + (f" ({e.unidad.lower()} de {e.moneda.lower()})" if e.unidad and e.moneda else ""), tit)
    for f, k in ((2, "Año"), (3, "Patrimonio"), (4, "Ganancia"), (5, "Dividendos")):
        I.write(f, 0, {"Año": "Año", "Patrimonio": "Patrimonio atribuible a los propietarios de la controladora", "Ganancia": "Ganancia (pérdida) atribuible a los propietarios", "Dividendos": "Dividendos"}[k], cab)
        for j, val in enumerate(e.fin[k]):
            if np.isfinite(val):
                I.write_number(f, j + 1, float(val), cab if k == "Año" else ent)
    f0 = 9                                            # fila Excel del primer período (base 1)
    I.write_row(f0 - 2, 0, ["Año", "Período", "ROE", "Payout", "g sin ajuste", "g usada", "¿Suavizado?"], cab)
    for i, q in t.iterrows():
        c, c0, f = L(i + 2), L(i + 1), f0 + i
        I.write_formula(f - 1, 0, f"={c}3", F(border=1, align="left"), int(q["Año"]))
        I.write(f - 1, 1, i + 1, gen)
        I.write_formula(f - 1, 2, f"={c}5/({c}4+{c0}4/2)" if e.metodo == "excel" else f"={c}5/(({c}4+{c0}4)/2)", pc, q["ROE"])
        I.write_formula(f - 1, 3, f"=IF({c}5=0,0,{c}6/{c}5)", pc, q["Payout"])
        I.write_formula(f - 1, 4, f"=C{f}*(1-D{f})", pc, q["g sin ajuste"])
        vec = q["Vecino"]
        suav = q["Ajustado"] and vec is not None and vec == vec
        I.write_formula(f - 1, 5, f"=E{f0 + int(vec)}*{qV}$C$7+E{f}*(1-{qV}$C$7)" if suav else f"=E{f}", pc, q["g"])
        I.write(f - 1, 6, "Sí" if suav else "No", gen)
    I.write(f0 + n, 0, "Los años atípicos se ponderan con el año normal más cercano: g = g vecino × 1/(1+Beta) + g propia × (1 − 1/(1+Beta)).", nota)
    rg, rx = f"{qI}$F${f0}:$F${f0 + n - 1}", f"$A${9}:$A${8 + n}"

    # --- Regresión
    R.set_column(0, 8, 15)
    R.write(0, 0, "Regresión y extrapolación", tit)
    R.write_row(1, 0, ["Modelo", "Intercepto (b0)", "Coeficiente (b1)", "R²", "Ponderación"], cab)
    col = ("A", "B", "C")
    for i, q in m.iterrows():
        X = f"${col[i]}$9:${col[i]}${8 + n}"
        R.write(i + 2, 0, q["Modelo"], gen)
        R.write_formula(i + 2, 1, f"=INTERCEPT({rg},{X})", dec, q["b0"])
        R.write_formula(i + 2, 2, f"=SLOPE({rg},{X})", dec, q["b1"])
        R.write_formula(i + 2, 3, f"=IFERROR(RSQ({rg},{X}),0)", dec, q["R2"])
        R.write_formula(i + 2, 4, f"=IF(SUM($D$3:$D$5)=0,1/3,D{i + 3}/SUM($D$3:$D$5))", pc, q["Peso"])
    R.write_row(7, 0, ["X", "LN(X)", "SIN(X)", "Año", "g histórica", "Extrapolación"], cab)
    for i, q in x.iterrows():
        f = i + 9
        R.write(i + 8, 0, i + 1, gen)
        R.write_formula(i + 8, 1, f"=LN(A{f})", dec, float(np.log(i + 1)))
        R.write_formula(i + 8, 2, f"=SIN(A{f})", dec, float(np.sin(i + 1)))
        R.write(i + 8, 3, int(q["Año"]), gen)
        if i < n:
            R.write_formula(i + 8, 4, f"={qI}F{f0 + i}", pc, q["Histórico"])
        else:
            R.write_blank(i + 8, 4, None, pc)
        R.write_formula(i + 8, 5, f"=($B$3+$C$3*A{f})*$E$3+($B$4+$C$4*B{f})*$E$4+($B$5+$C$5*C{f})*$E$5", pc, q["Extrapolación"])

    # --- Valor Terminal
    V.set_column(0, 0, 3); V.set_column(1, 1, 44); V.set_column(2, 2, 20); V.set_column(4, 10, 13)
    V.write(0, 1, "CAPM, WACC y valor terminal", tit)
    par = v["par"]
    np_, ni = (0 if par is None else len(par)), (0 if e.indice is None else len(e.indice))
    V.write_row(1, 1, ["Concepto", "Valor"], cab)

    def fila(f, nombre, formula, valor, fmt):
        V.write(f - 1, 1, nombre, gen)
        V.write_formula(f - 1, 2, formula, fmt, valor) if isinstance(formula, str) else V.write_number(f - 1, 2, valor, fmt)

    if v["anios"]:
        V.write(2, 1, "Rm (retorno anual del mercado)", gen)
        V.write_array_formula(2, 2, 2, 2, f"{{=PRODUCT(1+$J$3:$J${ni + 2})^(1/C8)-1}}", pc, v["Rm"])
        fila(8, "Años que cubre el índice", None, v["anios"], F(num_format="0.00", bg_color="#FFF8E1", border=1))
    else:
        fila(3, "Rm (retorno anual del mercado, escrito a mano)", None, v["Rm"], pcent)
    fila(4, "Rf (tasa libre de riesgo)", None, float(v["Rf"]), pcent)
    fila(5, "Crecimiento nominal del país", None, float(v["Gnom"]), pcent)
    if np_:
        fila(6, "Beta", f"=SUMPRODUCT($F$3:$F${np_ + 2}-AVERAGE($F$3:$F${np_ + 2}),$G$3:$G${np_ + 2}-AVERAGE($G$3:$G${np_ + 2}))/DEVSQ($G$3:$G${np_ + 2})", v["Beta"], dec)
    else:
        fila(6, "Beta (escrito a mano)", None, v["Beta"], dec)
    fila(7, "Beta reformulado 1/(1+Beta)", "=1/(1+MAX(C6,0))", v["w"], dec)
    for i, (k, nom) in enumerate(CUENTAS.items()):
        fila(10 + i, nom, None, float(e.cuentas[k]), ent)
    u = L(n + 1)
    fila(16, "Deuda", "=ABS(C10)+ABS(C11)", v["Deuda"], num)
    fila(17, "Equity (patrimonio promedio de los 2 últimos años)", f"=AVERAGE({qI}{L(n)}4:{u}4)", v["Equity"], num)
    fila(18, "Tax", "=IF(C13<=0,0,IF(OR(C14/C13<0,C14/C13>=1),0,C14/C13))", v["Tax"], pc)
    fila(19, "Ke = Rf + Beta × (Rm − Rf)", "=C4+C6*(C3-C4)", v["Ke"], pc)
    fila(20, "Kd = costos financieros / deuda", "=IF(C16=0,0,ABS(C12)/C16)", v["Kd"], pc)
    fila(21, "WACC", "=C19*C17/(C16+C17)+C20*(1-C18)*C16/(C16+C17)", v["WACC"], pc)
    fila(22, "Restricción = MIN(WACC, Ke, crecimiento nominal)", "=MIN(C21,C19,C5)", v["Restriccion"], pc)
    fila(23, "Media de la extrapolación", f"=AVERAGE({qR}F9:F{8 + N})", v["Media"], pc)
    V.write_row(24, 1, ["Escenario", "Valor terminal"], cab)
    fila(26, "Promedio", "=IF(C23>C22,C22-0.01,C23)", r.escenarios["Promedio"], pc)
    fila(27, "Optimista", "=AVERAGE(C26,C22)", r.escenarios["Optimista"], pc)
    fila(28, "Pesimista", "=AVERAGE(C26,0)", r.escenarios["Pesimista"], pc)
    V.set_column(3, 3, 15)
    V.write_row(29, 1, ["Datos del gráfico", "Inicio", "Valor terminal"], cab)
    for i, k in enumerate(r.escenarios):
        V.write(30 + i, 1, k, gen)
        V.write(30 + i, 2, 0, pc)
        V.write_formula(30 + i, 3, f"=C{26 + i}", pc, r.escenarios[k])
    if np_:
        V.write_row(1, 4, ["Fecha", "Var. empresa", "Var. mercado"], cab)
        for i, q in enumerate(par.itertuples(index=False), 2):
            V.write_datetime(i, 4, q[0].to_pydatetime(), fec)
            V.write_number(i, 5, float(q[1])); V.write_number(i, 6, float(q[2]))
    if ni:
        V.write_row(1, 8, ["Fecha índice", "Var. índice"], cab)
        for i, (a, b) in enumerate(e.indice[["Fecha", "Var"]].itertuples(index=False), 2):
            V.write_datetime(i, 8, a.to_pydatetime(), fec)
            V.write_number(i, 9, float(b))
    V.freeze_panes(2, 0)

    # --- Dashboard
    D.set_column(0, 0, 2); D.set_column(1, 1, 24); D.set_column(2, 2, 24); D.set_column(3, 3, 3); D.set_column(4, 20, 9)
    D.write(0, 1, ("EJEMPLO · " if e.es_demo else "") + f"Dashboard de crecimiento · {e.empresa}", tit)
    D.write_row(2, 1, [f"Empresa {e.empresa}", "Crecimientos proyectados"], cab)
    for i in range(PROYECCIONES):
        D.write(3 + i, 1, f"g{i + 1} ({int(x['Año'].iloc[n + i])})", gen)
        D.write_formula(3 + i, 2, f"={qR}F{9 + n + i}", pc, r.g[f"g{i + 1}"])
    D.write(8, 1, "gT", gen)
    D.write_formula(8, 2, f"=AVERAGE({qV}C26:C28)", pc, r.g["gT"])
    D.write_row(10, 1, ["Escenario terminal", "Tasa"], cab)
    for i, k in enumerate(r.escenarios):
        D.write(11 + i, 1, k, gen)
        D.write_formula(11 + i, 2, f"={qV}C{26 + i}", pc, r.escenarios[k])
    D.write(14, 1, "Fiabilidad de los datos", gen); D.write(14, 2, r.fiabilidad, gen)
    ch = wb.add_chart({"type": "scatter", "subtype": "straight_with_markers"})
    for nom, c, color in (("g histórica", "E", AZUL), ("Extrapolación", "F", NARANJA)):
        fin_ = 8 + (n if c == "E" else N)
        ch.add_series({"name": nom, "categories": f"={qR}$D$9:$D${fin_}", "values": f"={qR}${c}$9:${c}${fin_}", "line": {"color": color, "width": 2},
                       "marker": {"type": "circle", "size": 6, "fill": {"color": color}, "border": {"color": color}}})
    ch.set_title({"name": "Extrapolación", "name_font": {"size": 13}}); ch.set_legend({"position": "bottom"})
    ch.set_x_axis({"min": int(x["Año"].iloc[0]) - 1, "max": int(x["Año"].iloc[-1]) + 1, "num_format": "0", "major_gridlines": {"visible": False}, "label_position": "low"})
    ch.set_y_axis({"num_format": "0.0%", "major_gridlines": {"visible": True, "line": {"color": "#E6E6E6"}}}); ch.set_size({"width": 560, "height": 320})
    D.insert_chart("E3", ch)
    c2 = wb.add_chart({"type": "line"})
    for i, k in enumerate(r.escenarios):
        c2.add_series({"name": k, "categories": f"={qV}$C$30:$D$30", "values": f"={qV}$C${31 + i}:$D${31 + i}", "line": {"color": COLOR_ESC[k], "width": 2},
                       "marker": {"type": "circle", "size": 6, "fill": {"color": COLOR_ESC[k]}, "border": {"color": COLOR_ESC[k]}}})
    c2.set_title({"name": "Proyecciones del valor terminal", "name_font": {"size": 13}}); c2.set_legend({"position": "bottom"})
    c2.set_y_axis({"num_format": "0.0%", "major_gridlines": {"visible": True, "line": {"color": "#E6E6E6"}}})
    c2.set_size({"width": 560, "height": 320})
    D.insert_chart("N3", c2)
    D.write(16, 1, "Análisis", cab); D.write_blank(16, 2, None, cab)
    for i, q in enumerate(r.analisis):
        D.merge_range(17 + i, 1, 17 + i, 2, q, txt)
        D.set_row(17 + i, 15 * (len(q) // 50 + 1))

    # --- Sensibilidad y advertencias
    S.set_column(0, 0, 34); S.set_column(1, 6, 11)
    S.write(0, 0, "Comparación de métodos y sensibilidad", tit)
    S.write(1, 0, "Valores calculados por la app; no se actualizan con las fórmulas.", nota)
    S.write_row(2, 0, ["Caso", *r.g.keys()], cab)
    for i, (_, q) in enumerate([z for d in (r.comparacion, r.sensibilidad.iloc[1:]) for z in d.iterrows()], 3):
        S.write(i, 0, q.iloc[0], gen)
        for j, y in enumerate(q.iloc[1:], 1):
            S.write_number(i, j, float(y), pc)
    A.set_column(0, 0, 12); A.set_column(1, 1, 38); A.set_column(2, 3, 62)
    A.write(0, 0, "Advertencias y bitácora del bucle", tit)
    A.merge_range(1, 0, 1, 3, texto_cierre(r), ale); A.set_row(1, 50)
    A.write_row(3, 0, ["Estado", "Dato", "Detalle", ""], cab)
    f = 4
    for dato, estado, det in r.control:
        A.write_row(f, 0, [estado, dato, det, ""], txt); f += 1
    f += 1
    A.write_row(f, 0, ["Nivel", "Hallazgo", "Detalle", "Efecto"], cab)
    f += 1
    for a in r.avisos:
        A.write_row(f, 0, [a.nivel, a.tema, a.detalle, a.efecto], txt); f += 1
    f += 1
    A.write_row(f, 0, ["Vuelta", "Pasada", "Resultado", ""], cab)
    for b in r.bitacora:
        f += 1
        A.write_row(f, 0, b, txt)
    for h in (D, I, R, V, S, A):
        h.set_landscape(); h.set_paper(9); h.fit_to_pages(1, 0)
    wb.set_properties({"title": f"Dashboard de crecimiento {e.empresa}", "author": autor})
    wb.close()
    return bio.getvalue()
