"""
Generación del informe descargable (PDF y Excel) y de las gráficas.
"""
import io
import os
from datetime import datetime

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import pandas as pd
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (Image, KeepTogether, PageBreak, Paragraph, SimpleDocTemplate, Spacer,
                                Table, TableStyle)

from motor import explicaciones, millones, nombre_mes, num, pct, pesos

AZUL, NARANJA, GRIS, GRIS_CLARO, TINTA = "#1F6FCC", "#F47230", "#666666", "#C8C8C8", "#14213D"
_FMT_M = mtick.FuncFormatter(lambda x, _: f"${x/1e6:,.0f} M")


# ==============================================================================
# GRÁFICAS
# ==============================================================================
def _png(fig):
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=160, bbox_inches="tight")
    plt.close(fig)
    buf.seek(0)
    return buf.getvalue()


def _estilo(ax):
    ax.spines[["top", "right"]].set_visible(False)
    ax.grid(axis="y", alpha=.25)


def grafica_proyeccion(r):
    fig, ax = plt.subplots(figsize=(8, 4.2))
    etq = ["Facturado\nmes actual", "Proyección\nmes siguiente", "Meta\nequilibrio",
           f"Meta +{r['margen']*100:.0f} %\nganancia"]
    val = [r["total_ref"], r["proyeccion"], r["meta_eq"], r["meta_gn"]]
    ax.bar(etq, val, color=[GRIS_CLARO, AZUL, NARANJA, NARANJA], width=.6, edgecolor="white")
    ax.axhline(r["gasto"], color=TINTA, lw=1, ls="--")
    ax.text(-0.3, r["gasto"], "gasto mensual", va="bottom", fontsize=8)
    for i, v in enumerate(val):
        ax.text(i, v, millones(v), ha="center", va="bottom", fontsize=9)
    ax.yaxis.set_major_formatter(_FMT_M)
    ax.set_title("Proyección frente a la meta de equilibrio", fontweight="bold")
    _estilo(ax)
    return _png(fig)


def grafica_areas(r):
    t = r["metas"]["Área de servicio"].sort_values("Meta equilibrio")
    fig, ax = plt.subplots(figsize=(8, 0.5 * len(t) + 1.2))
    y = range(len(t))
    ax.barh([i + 0.2 for i in y], t["Proyección"], height=.4, color=AZUL, label="Proyección")
    ax.barh([i - 0.2 for i in y], t["Meta equilibrio"], height=.4, color=NARANJA, label="Meta equilibrio")
    ax.set_yticks(list(y), [s.title() for s in t.index])
    ax.xaxis.set_major_formatter(_FMT_M)
    ax.legend(frameon=False, loc="lower right")
    ax.set_title("Proyección y meta de equilibrio por área", fontweight="bold")
    ax.spines[["top", "right"]].set_visible(False)
    ax.grid(axis="x", alpha=.25)
    return _png(fig)


def grafica_modelos(r):
    t = r["evaluacion"]["tabla"]
    mejor = r["evaluacion"]["mejor"]
    fig, axes = plt.subplots(1, 2, figsize=(9, 3.4))
    for ax, met, fmt in [(axes[0], "RMSE CV", True), (axes[1], "R² prueba", False)]:
        ax.bar(t.index, t[met], color=[AZUL if i == mejor else GRIS_CLARO for i in t.index], edgecolor="white")
        for i, v in enumerate(t[met]):
            ax.text(i, v, millones(v) if fmt else num(v, 2), ha="center", va="bottom", fontsize=8)
        if fmt:
            ax.yaxis.set_major_formatter(mtick.FuncFormatter(lambda x, _: f"${x/1e6:,.1f} M"))
        ax.set_title(met.replace("²", "2") + (" (menor es mejor)" if fmt else " (mayor es mejor)"), fontsize=10, fontweight="bold")
        ax.tick_params(axis="x", labelsize=8)
        _estilo(ax)
    plt.tight_layout()
    return _png(fig)


def grafica_prueba(r):
    p = r["evaluacion"]["prueba"]
    fig, ax = plt.subplots(figsize=(9, 3.6))
    ax.plot(p.index, p["Real"], color=TINTA, lw=2.5, marker="o", label="Real")
    for n, (c, ls) in {"Regresión Lineal": (GRIS, ":"), "Random Forest": (AZUL, "-"),
                       "Gradient Boosting": (NARANJA, "--")}.items():
        ax.plot(p.index, p[n], color=c, ls=ls, lw=2, marker="o", ms=4, label=n)
    ax.yaxis.set_major_formatter(_FMT_M)
    ax.legend(frameon=False, fontsize=8)
    ax.set_title("Semana de prueba: facturación diaria real vs. predicha", fontweight="bold")
    _estilo(ax)
    fig.autofmt_xdate()
    return _png(fig)


def grafica_diaria(r):
    d = r["proy_diaria"]
    fig, ax = plt.subplots(figsize=(9, 3.4))
    colores = [AZUL if f.dayofweek < 5 else GRIS_CLARO for f in d.index]
    ax.bar(d.index.day, d.values, color=colores, edgecolor="white")
    ax.yaxis.set_major_formatter(_FMT_M)
    a, m = r["mes_obj"]
    ax.set_title(f"Facturación diaria proyectada - {nombre_mes(a, m)} (gris = fin de semana)", fontweight="bold")
    ax.set_xlabel("Día del mes")
    _estilo(ax)
    return _png(fig)


def grafica_barras(tabla, titulo, top=10):
    t = tabla.drop(index="OTROS", errors="ignore").head(top).iloc[::-1]
    fig, ax = plt.subplots(figsize=(8, 0.42 * len(t) + 1.2))
    ax.barh([str(i)[:45] for i in t.index], t["Meta equilibrio"], color=NARANJA, label="Meta equilibrio")
    ax.barh([str(i)[:45] for i in t.index], t["Proyección"], color=AZUL, height=.5, label="Proyección")
    ax.xaxis.set_major_formatter(_FMT_M)
    ax.legend(frameon=False, fontsize=8, loc="lower right")
    ax.set_title(titulo, fontweight="bold")
    ax.tick_params(axis="y", labelsize=8)
    ax.spines[["top", "right"]].set_visible(False)
    ax.grid(axis="x", alpha=.25)
    return _png(fig)


def todas_las_graficas(r):
    m = r["metas"]
    return {
        "proyeccion": grafica_proyeccion(r),
        "diaria": grafica_diaria(r),
        "areas": grafica_areas(r),
        "modelos": grafica_modelos(r),
        "prueba": grafica_prueba(r),
        "programas": grafica_barras(m["Programas"], "Programas: proyección y meta"),
        "medicos": grafica_barras(m["Médicos / profesionales"], "Top 10 profesionales: proyección y meta"),
        "eps": grafica_barras(m["EPS"], "EPS: proyección y meta"),
        "servicios": grafica_barras(m["Tipo de servicio"], "Top 10 tipos de servicio: proyección y meta"),
    }


# ==============================================================================
# EXCEL
# ==============================================================================
def excel_bytes(r):
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    txt = explicaciones(r)
    a_obj, m_obj = r["mes_obj"]
    resumen = pd.DataFrame({
        "Concepto": ["Mes de referencia", "Mes proyectado", "Días hábiles del mes proyectado", "Modelo usado",
                     "Facturado mes de referencia", "Proyección mes siguiente", "Gasto mensual",
                     "Meta de equilibrio", f"Meta con {r['margen']*100:.0f} % de ganancia",
                     "Brecha para el equilibrio", "Cápita (ingreso fijo)", "Facturación por evento necesaria"],
        "Valor": [nombre_mes(*r["mes_ref"]), nombre_mes(a_obj, m_obj), r["habiles"], r["evaluacion"]["mejor"],
                  r["total_ref"], r["proyeccion"], r["gasto"], r["meta_eq"], r["meta_gn"],
                  r["meta_eq"] - r["proyeccion"], r["escenario"]["capita"], r["escenario"]["evento_meta_eq"]],
    })
    explic = pd.DataFrame({"Tema": list(txt.keys()), "Explicación": list(txt.values())})

    hojas = {"Resumen": resumen, "Explicación": explic, "Modelos": r["evaluacion"]["tabla"].reset_index()}
    nombres = {"Área de servicio": "Por área", "Tipo de consulta": "Por tipo consulta",
               "Consultas más facturadas": "Consultas detalle", "Programas": "Por programa",
               "Médicos / profesionales": "Por profesional", "Especialidad": "Por especialidad",
               "EPS": "Por EPS", "Régimen": "Por régimen", "Tipo de servicio": "Por tipo servicio",
               "Escenario evento por EPS": "Escenario evento"}
    for k, v in r["metas"].items():
        hojas[nombres[k]] = v.reset_index()

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        for nombre, d in hojas.items():
            d.to_excel(w, sheet_name=nombre, index=False)
            ws = w.sheets[nombre]
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="14213D")
                c.alignment = Alignment(wrap_text=True, vertical="center")
            for j, col in enumerate(d.columns, start=1):
                letra = get_column_letter(j)
                ancho = 90 if col == "Explicación" else min(max(len(str(col)), 14) + 4, 50)
                if j == 1:
                    ancho = max(ancho, 28)
                ws.column_dimensions[letra].width = ancho
                fmt = None
                if col in ("Participación",):
                    fmt = "0.0%"
                elif col.startswith(("R²",)):
                    fmt = "0.000"
                elif col.endswith("%"):
                    fmt = "0.0"
                elif col in ("Cantidad", "Unidades meta", "Por día hábil"):
                    fmt = "#,##0"
                elif d[col].dtype.kind in "fi":
                    fmt = '"$"#,##0'
                if fmt:
                    for celda in ws[letra][1:]:
                        celda.number_format = fmt
                if col == "Explicación":
                    for celda in ws[letra][1:]:
                        celda.alignment = Alignment(wrap_text=True, vertical="top")
            if nombre == "Resumen":
                for fila in ws.iter_rows(min_row=2):
                    if isinstance(fila[1].value, (int, float)) and fila[0].value != "Días hábiles del mes proyectado":
                        fila[1].number_format = '"$"#,##0'
    return buf.getvalue()


# ==============================================================================
# PDF
# ==============================================================================
def _estilos():
    s = getSampleStyleSheet()
    return {
        "titulo": ParagraphStyle("t", parent=s["Title"], fontSize=18, leading=22, textColor=colors.HexColor(TINTA)),
        "sub": ParagraphStyle("s", parent=s["Normal"], fontSize=10, alignment=TA_CENTER, textColor=colors.HexColor(GRIS)),
        "h1": ParagraphStyle("h1", parent=s["Heading2"], fontSize=13, textColor=colors.HexColor(AZUL), spaceBefore=10),
        "p": ParagraphStyle("p", parent=s["Normal"], fontSize=9.5, leading=13),
        "celda": ParagraphStyle("c", parent=s["Normal"], fontSize=7.5, leading=9),
        "nota": ParagraphStyle("n", parent=s["Normal"], fontSize=8, leading=10, textColor=colors.HexColor(GRIS)),
    }


def _tabla_pdf(df, columnas, est, anchos=None, primera="", max_filas=25):
    d = df.reset_index().head(max_filas)
    cab = [primera or d.columns[0]] + columnas
    blanco = ParagraphStyle("hc", parent=est["celda"], textColor=colors.white)
    filas = [[Paragraph(f"<b>{str(c).replace('²', '2').replace('_', ' ')}</b>", blanco) for c in cab]]
    for _, row in d.iterrows():
        f = [Paragraph(str(row.iloc[0])[:60], est["celda"])]
        for c in columnas:
            v = row[c]
            if c == "Participación":
                f.append(pct(v))
            elif c in ("Cantidad", "Unidades meta", "Por día hábil"):
                f.append(num(v))
            elif c.startswith("R²"):
                f.append(num(v, 2))
            elif c.endswith("%"):
                f.append(num(v, 1) + " %")
            else:
                f.append(millones(v))
        filas.append(f)
    if anchos is None:
        anchos = [5.2 * cm] + [(17.5 - 5.2) / len(columnas) * cm] * len(columnas)
    t = Table(filas, colWidths=anchos, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(TINTA)),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTSIZE", (0, 0), (-1, -1), 7.5),
        ("ALIGN", (1, 1), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#EEF3F9")]),
        ("LINEBELOW", (0, 0), (-1, -1), 0.25, colors.HexColor(GRIS_CLARO)),
    ]))
    return t


def _img(png, ancho_cm=17):
    img = Image(io.BytesIO(png))
    ratio = img.imageHeight / img.imageWidth
    img.drawWidth = ancho_cm * cm
    img.drawHeight = ancho_cm * cm * ratio
    return img


def pdf_bytes(r, logo1=None, logo2=None, graficas=None, institucion="E.S.E. Hospital Local de Yotoco"):
    """logo1 y logo2: rutas o bytes de imagen (PNG/JPG). Se ubican a izquierda y derecha del encabezado."""
    est = _estilos()
    txt = {k: v.replace("R²", "R2") for k, v in explicaciones(r).items()}
    g = graficas or todas_las_graficas(r)
    a_ref, m_ref = r["mes_ref"]
    a_obj, m_obj = r["mes_obj"]

    def _lee(logo):
        if logo is None:
            return None
        if isinstance(logo, (bytes, bytearray)):
            return io.BytesIO(logo)
        return logo if os.path.exists(str(logo)) else None

    l1, l2 = _lee(logo1), _lee(logo2)
    l1b = l1.getvalue() if isinstance(l1, io.BytesIO) else l1
    l2b = l2.getvalue() if isinstance(l2, io.BytesIO) else l2

    def encabezado(canv, doc):
        canv.saveState()
        ancho, alto = A4
        for logo, x, alinea in [(l1b, 1.5 * cm, "izq"), (l2b, ancho - 1.5 * cm, "der")]:
            if logo is None:
                continue
            fuente = io.BytesIO(logo) if isinstance(logo, (bytes, bytearray)) else logo
            from reportlab.lib.utils import ImageReader
            ir = ImageReader(fuente)
            iw, ih = ir.getSize()
            h = 1.4 * cm
            w = h * iw / ih
            canv.drawImage(ir, x if alinea == "izq" else x - w, alto - 2.1 * cm, w, h, mask="auto")
        canv.setFont("Helvetica", 8)
        canv.setFillColor(colors.HexColor(GRIS))
        canv.drawCentredString(ancho / 2, alto - 1.4 * cm, institucion)
        canv.drawCentredString(ancho / 2, alto - 1.8 * cm, "Proyección de facturación - Metodología CRISP-DM")
        canv.setStrokeColor(colors.HexColor(GRIS_CLARO))
        canv.line(1.5 * cm, alto - 2.3 * cm, ancho - 1.5 * cm, alto - 2.3 * cm)
        canv.drawRightString(ancho - 1.5 * cm, 1.0 * cm, f"Página {doc.page}")
        canv.drawString(1.5 * cm, 1.0 * cm, f"Generado el {datetime.now():%d/%m/%Y %H:%M}")
        canv.restoreState()

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=2.8 * cm, bottomMargin=1.6 * cm,
                            leftMargin=1.5 * cm, rightMargin=1.5 * cm,
                            title=f"Proyección de facturación - {nombre_mes(a_obj, m_obj)}")
    E = []
    E.append(Paragraph(f"Informe de proyección de facturación<br/>{nombre_mes(a_obj, m_obj).capitalize()}", est["titulo"]))
    E.append(Paragraph(f"{institucion} · Datos de referencia: {nombre_mes(a_ref, m_ref)}", est["sub"]))
    E.append(Spacer(1, 10))

    brecha = r["meta_eq"] - r["proyeccion"]
    kpi = [["Facturado\nmes de referencia", "Proyección\nmes siguiente", "Gasto mensual\n(meta equilibrio)",
            "Brecha para el\nequilibrio"],
           [millones(r["total_ref"]), millones(r["proyeccion"]), millones(r["gasto"]), millones(brecha)]]
    tk = Table(kpi, colWidths=[4.5 * cm] * 4)
    tk.setStyle(TableStyle([
        ("FONTSIZE", (0, 0), (-1, 0), 8), ("TEXTCOLOR", (0, 0), (-1, 0), colors.HexColor(GRIS)),
        ("FONTSIZE", (0, 1), (-1, 1), 15), ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
        ("TEXTCOLOR", (0, 1), (2, 1), colors.HexColor(AZUL)),
        ("TEXTCOLOR", (3, 1), (3, 1), colors.HexColor(NARANJA if brecha > 0 else AZUL)),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor(GRIS_CLARO)),
        ("INNERGRID", (0, 0), (-1, -1), 0.25, colors.HexColor(GRIS_CLARO)),
        ("TOPPADDING", (0, 1), (-1, 1), 8), ("BOTTOMPADDING", (0, 1), (-1, 1), 8),
    ]))
    E += [tk, Spacer(1, 10)]

    E.append(Paragraph("1. Resumen ejecutivo", est["h1"]))
    E.append(Paragraph(txt["resumen"], est["p"]))
    E.append(_img(g["proyeccion"], 14))
    E.append(_img(g["diaria"], 16))

    E.append(KeepTogether([Paragraph("2. Modelo predictivo", est["h1"]),
                           Paragraph(txt["modelo"], est["p"]), _img(g["modelos"], 16)]))
    E.append(_tabla_pdf(r["evaluacion"]["tabla"], ["MAE CV", "RMSE CV", "R² CV", "RMSE prueba", "R² prueba",
                                                    "Error semana prueba %"], est, primera="Modelo"))
    E.append(_img(g["prueba"], 16))

    secciones = [
        ("3. Metas por área de servicio", "areas", "Área de servicio",
         ["Facturado", "Proyección", "Meta equilibrio", "Meta ganancia", "Brecha", "Meta por día hábil"], "areas"),
        ("4. Metas por tipo de consulta", "consultas", "Tipo de consulta",
         ["Facturado", "Meta equilibrio", "Brecha", "Cantidad", "Unidades meta", "Por día hábil"], None),
        ("5. Consultas más facturadas", None, "Consultas más facturadas",
         ["Facturado", "Meta equilibrio", "Cantidad", "Unidades meta", "Por día hábil"], None),
        ("6. Metas por programa", "programas", "Programas",
         ["Facturado", "Meta equilibrio", "Brecha", "Cantidad", "Unidades meta", "Por día hábil"], "programas"),
        ("7. Metas por médico / profesional", "medicos", "Médicos / profesionales",
         ["Facturado", "Participación", "Proyección", "Meta equilibrio", "Brecha"], "medicos"),
        ("8. Metas por especialidad", None, "Especialidad",
         ["Facturado", "Participación", "Proyección", "Meta equilibrio", "Brecha"], None),
        ("9. Metas por EPS y régimen", "eps", "EPS",
         ["Facturado", "Participación", "Proyección", "Meta equilibrio", "Brecha"], "eps"),
        (None, None, "Régimen", ["Facturado", "Participación", "Proyección", "Meta equilibrio", "Brecha"], None),
        ("10. Metas por tipo de servicio", None, "Tipo de servicio",
         ["Facturado", "Meta equilibrio", "Brecha", "Cantidad", "Unidades meta", "Por día hábil"], "servicios"),
    ]
    for titulo, clave_txt, clave_tabla, cols, clave_graf in secciones:
        bloque = []
        if titulo:
            if titulo.startswith("3."):
                E.append(PageBreak())
            bloque.append(Paragraph(titulo, est["h1"]))
        if clave_txt:
            bloque.append(Paragraph(txt[clave_txt], est["p"]))
            bloque.append(Spacer(1, 4))
        if clave_graf:
            bloque.append(_img(g[clave_graf], 14))
        E.append(KeepTogether(bloque) if len(bloque) < 4 else bloque[0])
        if len(bloque) >= 4:
            E += bloque[1:]
        if titulo is None:
            E.append(Paragraph("Por régimen:", est["p"]))
        E.append(_tabla_pdf(r["metas"][clave_tabla], cols, est))
        E.append(Spacer(1, 6))

    E.append(KeepTogether([Paragraph("11. Escenario cápita frente a evento", est["h1"]),
                           Paragraph(txt["capita"], est["p"])]))
    E.append(_tabla_pdf(r["metas"]["Escenario evento por EPS"],
                        ["Facturado evento", "Participación", "Meta evento equilibrio", "Brecha"], est))

    E.append(KeepTogether([Paragraph("12. Calidad de los datos y limitaciones", est["h1"])]))
    c = r["calidad"]
    E.append(Paragraph(
        f"Se leyeron {num(c['registros_leidos'])} registros y se usaron {num(c['registros_validos'])} "
        f"(documentos cerrados con valor positivo). Se detectaron {num(c['atipicos'])} ítems de alto valor "
        f"(por encima de {pesos(c['limite_atipicos'])}); son servicios reales y se conservaron. "
        + txt["limitaciones"], est["p"]))
    E.append(Spacer(1, 8))
    E.append(Paragraph(
        "Cómo leer las tablas: <b>Proyección</b> es lo que se facturaría si la operación sigue igual; "
        "<b>Meta equilibrio</b> es lo que se debe facturar para cubrir el gasto; <b>Brecha</b> es la diferencia; "
        "<b>Unidades meta</b> es el número de servicios necesarios según el valor promedio. "
        "Las metas se reparten según el peso actual de cada categoría.", est["nota"]))

    doc.build(E, onFirstPage=encabezado, onLaterPages=encabezado)
    return buf.getvalue()
