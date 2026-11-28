"""
Proyección de facturación del próximo mes - E.S.E. Hospital Local de Yotoco
Sube el consolidado de facturación (Excel), calcula la proyección del mes siguiente,
las metas por área, consulta, programa, médico, EPS y servicio, y genera el informe
en PDF y Excel para descargar.

Autora: Laura Juliana Loaiza Saavedra · UNIMINUTO
Ejecutar en local:  streamlit run app.py
"""
import io
import re
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
import streamlit as st

st.set_page_config(page_title="Proyección de facturación", page_icon="🏥", layout="wide")

RAIZ = Path(__file__).resolve().parent
MESES = [
    "", "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"
]
TIPOS_DIA = {
    "D0": "Lunes", "D1": "Martes", "D2": "Miércoles", "D3": "Jueves", "D4": "Viernes",
    "SAB": "Sábado", "DOM": "Domingo", "FES": "Festivo"
}


# ==============================================================================
# FORMATOS
# ==============================================================================
def num(x, d=0):
    x = 0 if pd.isna(x) else float(x)
    return f"{x:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def mill(x):
    x = 0 if pd.isna(x) else float(x)
    return f"${num(x / 1e6, 1)} M"


def pesos(x):
    x = 0 if pd.isna(x) else float(x)
    return f"${num(x)}"


def pct(x, d=1):
    x = 0 if pd.isna(x) else float(x)
    return f"{num(x * 100, d)} %"


def mes_txt(a, m):
    return f"{MESES[m]} de {a}"


# ==============================================================================
# FESTIVOS DE COLOMBIA (Ley Emiliani) Y CALENDARIO
# ==============================================================================
def pascua(y):
    a, b, c = y % 19, y // 100, y % 100
    d, e = b // 4, b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = c // 4, c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    return date(y, (h + l - 7 * m + 114) // 31, ((h + l - 7 * m + 114) % 31) + 1)


def festivos(y):
    lunes = lambda d: d + timedelta(days=(7 - d.weekday()) % 7)
    p = pascua(y)
    fijos = [
        date(y, 1, 1), date(y, 5, 1), date(y, 7, 20), date(y, 8, 7), date(y, 12, 8), date(y, 12, 25),
        p - timedelta(3), p - timedelta(2), p + timedelta(43), p + timedelta(64), p + timedelta(71)
    ]
    movibles = [
        date(y, 1, 6), date(y, 3, 19), date(y, 6, 29), date(y, 8, 15), date(y, 10, 12),
        date(y, 11, 1), date(y, 11, 11)
    ]
    return set(fijos + [lunes(d) for d in movibles])


def tipo_dia(d):
    if d in festivos(d.year):
        return "FES"
    w = d.weekday()
    return "SAB" if w == 5 else "DOM" if w == 6 else f"D{w}"


def dias_mes(y, m):
    ini = date(y, m, 1)
    fin = date(y + (m == 12), m % 12 + 1, 1)
    return [ini + timedelta(i) for i in range((fin - ini).days)]


# ==============================================================================
# LECTURA Y PREPARACIÓN
# ==============================================================================
def sin_codigo(s):
    s = str(s)
    return s.split("-", 1)[1].strip() if "-" in s[:5] else s.strip()


def tipo_consulta(rips, art):
    if rips != "01-CONSULTA":
        return None
    n = art.upper()
    if "URGENCIA" in n:
        return "Urgencias"
    if "PRIORITARIA" in n:
        return "Prioritaria"
    if re.search(r"CONTROL|CTROL|INGRESO PROGRAMA", n):
        return "Control / programa"
    if re.search(r"PRIMERA VEZ|1A VEZ|INSCRIPCION", n):
        return "Primera vez"
    return "Otras consultas"


PROGRAMAS = [
    ("Hipertensión y diabetes", r"HIPERTENSION|HTA| DM|DIABETES"),
    ("Materno-perinatal", r"PRENATAL|MATERNA|PUERPERIO|RECIEN NACIDO|EMBARAZ"),
    ("Primera infancia e infancia", r"INFANCIA"),
    ("Adolescencia y juventud", r"ADOLESCEN|JOVEN|JUVENTUD"),
    ("Adultez y vejez", r"ADULTEZ|VEJEZ|ADULTO"),
    ("Planificación familiar", r"PLANIFICACION"),
    ("Salud oral", r"ODONTO|PLACA|SELLANTE|FLUOR|DETARTRAJE|HIGIENE ORAL"),
    ("Vacunación", r"VACUNA"),
]


def programa(art, serv):
    n = " " + art.upper()
    for nombre, patron in PROGRAMAS:
        if re.search(patron, n):
            return nombre
    return "Otras actividades PyP" if "PYP" in serv.upper() else None


def grupo_eps(n):
    n = n.upper()
    for clave, g in [
        ("EMSSANAR", "EMSSANAR"), ("NUEVA EPS", "NUEVA EPS"), ("SOS", "SOS"), ("SURA", "SURA"),
        ("COOSALUD", "COOSALUD"), ("SALUD TOTAL", "SALUD TOTAL"), ("SOAT", "SOAT"),
        ("PARTICULAR", "PARTICULAR"), ("A.R.L", "ARL")
    ]:
        if clave in n:
            return g
    return "OTRAS"


REQUERIDAS = ["ANO", "MES", "DIA", "VALOR FACTURADO", "C. COSTOS DETALLE", "ESTADO DEL DOCUMENTO"]


def leer_excel(datos):
    xls = pd.ExcelFile(io.BytesIO(datos))
    hoja = next((h for h in xls.sheet_names if h.strip().lower() == "plantilla de informe"), xls.sheet_names[0])
    df = pd.read_excel(xls, sheet_name=hoja)
    df.columns = df.columns.astype(str).str.strip()
    falta = [c for c in REQUERIDAS if c not in df.columns]
    if falta:
        raise ValueError(f"Al archivo le faltan estas columnas: {', '.join(falta)}")
    return df


def preparar(df):
    leidos = len(df)
    df = df.copy()
    df["VALOR FACTURADO"] = pd.to_numeric(df["VALOR FACTURADO"], errors="coerce")
    df = df[
        (df["VALOR FACTURADO"] > 0) &
        (df["ESTADO DEL DOCUMENTO"].astype(str).str.strip().str.upper() == "CERRADO")
    ]
    for c in ["ANO", "MES", "DIA"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df = df.dropna(subset=["ANO", "MES", "DIA"])
    fechas = []
    for a, m, d in zip(df["ANO"], df["MES"], df["DIA"]):
        try:
            fechas.append(date(int(a), int(m), int(d)))
        except ValueError:
            fechas.append(None)
    df["FECHA"] = fechas
    df = df.dropna(subset=["FECHA"])

    for c in [
        "NOMBRE ARTICULO", "TIPO SERVICIO", "NOMBRE PROFESIONAL", "ESPECIALIDAD",
        "CONCEPTO_RIPS", "NOMBRE ENTIDAD", "TIPO ENTIDAD", "RUBRO ENTIDAD"
    ]:
        df[c] = df[c].fillna("SIN DATO").astype(str).str.strip() if c in df.columns else "SIN DATO"

    df["CANTIDAD"] = pd.to_numeric(df.get("CANTIDAD", 1), errors="coerce").fillna(1)
    df["AREA"] = df["C. COSTOS DETALLE"].map(sin_codigo)
    df["TIPO_CONSULTA"] = [tipo_consulta(r, a) for r, a in zip(df["CONCEPTO_RIPS"], df["NOMBRE ARTICULO"])]
    df["PROGRAMA"] = [programa(a, s) for a, s in zip(df["NOMBRE ARTICULO"], df["TIPO SERVICIO"])]
    df["EPS"] = df["NOMBRE ENTIDAD"].map(grupo_eps)
    df["REGIMEN"] = df["TIPO ENTIDAD"].map(sin_codigo)
    df["ESPECIALIDAD"] = df["ESPECIALIDAD"].map(sin_codigo)
    df["CAPITA"] = df["RUBRO ENTIDAD"].str.upper().str.startswith("CAPITADO")

    if df.empty:
        raise ValueError("No se encontraron registros cerrados con valor facturado.")
    return df, leidos


# ==============================================================================
# MÉTODO: PROMEDIO DIARIO POR ÁREA Y TIPO DE DÍA, APLICADO AL CALENDARIO
# ==============================================================================
def promedios(df, dias):
    tipos = pd.Series({d: tipo_dia(d) for d in dias})
    n_tipo = tipos.value_counts()
    sub = df[df["FECHA"].isin(set(dias))]
    suma = (
        sub.assign(TIPO=sub["FECHA"].map(tipos))
        .groupby(["AREA", "TIPO"])["VALOR FACTURADO"]
        .sum()
        .unstack(fill_value=0)
    )
    prom = pd.DataFrame(index=sorted(df["AREA"].unique()), columns=list(TIPOS_DIA), dtype=float)
    for t in TIPOS_DIA:
        if n_tipo.get(t, 0):
            prom[t] = suma[t].reindex(prom.index).fillna(0) / n_tipo[t] if t in suma else 0.0
    prom["FES"] = prom["FES"].fillna(prom["DOM"])
    return prom.fillna(0)


def proyectar(prom, dias):
    tipos = [tipo_dia(d) for d in dias]
    por_area = sum((prom[t] for t in tipos), start=pd.Series(0.0, index=prom.index))
    diaria = pd.Series([prom[t].sum() for t in tipos], index=[d.day for d in dias])
    return por_area, diaria


def tabla_metas(base, campo, ref_total, proy, meta_eq, meta_gn, habiles, top=None, unidades=False):
    g = base.dropna(subset=[campo]).groupby(campo).agg(
        Facturado=("VALOR FACTURADO", "sum"),
        Cantidad=("CANTIDAD", "sum")
    )
    g = g.sort_values("Facturado", ascending=False)
    if top and len(g) > top:
        otros = g.iloc[top:].sum()
        g = g.iloc[:top]
        g.loc["OTROS"] = otros
    denom = ref_total if ref_total else 1.0
    g["Participación"] = g["Facturado"] / denom
    g["Proyección"] = g["Participación"] * proy
    g["Meta equilibrio"] = g["Participación"] * meta_eq
    g["Meta ganancia"] = g["Participación"] * meta_gn
    g["Brecha"] = g["Meta equilibrio"] - g["Proyección"]
    cols = ["Facturado", "Participación", "Proyección", "Meta equilibrio", "Brecha"]
    if unidades:
        g["Valor promedio"] = g["Facturado"] / g["Cantidad"].where(g["Cantidad"] > 0, 1)
        g["Unidades meta"] = g["Meta equilibrio"] / g["Valor promedio"].where(g["Valor promedio"] > 0, 1)
        g["Por día hábil"] = g["Unidades meta"] / max(habiles, 1)
        cols = ["Facturado", "Meta equilibrio", "Brecha", "Cantidad", "Unidades meta", "Por día hábil"]
    return g[cols].fillna(0)


def analizar(df, leidos, gasto, margen, capita_real, mes_obj):
    ult = max(df["FECHA"])
    y_r, m_r = ult.year, ult.month
    meses = sorted({(d.year, d.month) for d in df["FECHA"]})
    dias = [d for a, m in meses for d in dias_mes(a, m)]
    y_o, m_o = mes_obj or ((y_r + 1, 1) if m_r == 12 else (y_r, m_r + 1))
    dias_o = dias_mes(y_o, m_o)
    habiles = sum(tipo_dia(d).startswith("D") and tipo_dia(d) != "DOM" for d in dias_o)
    n_fest = sum(tipo_dia(d) == "FES" for d in dias_o)

    prom = promedios(df, dias)
    por_area, diaria = proyectar(prom, dias_o)
    proy = float(por_area.sum()) or 1.0

    corte = max(dias) - timedelta(6)
    p_ant = promedios(df[df["FECHA"] < corte], [d for d in dias if d < corte])
    pred = float(proyectar(p_ant, [d for d in dias if d >= corte])[0].sum()) if not p_ant.empty else 0.0
    real = float(df.loc[df["FECHA"] >= corte, "VALOR FACTURADO"].sum())

    ref = df[[(d.year, d.month) == (y_r, m_r) for d in df["FECHA"]]]
    total_ref = float(ref["VALOR FACTURADO"].sum())
    meta_eq, meta_gn = gasto, gasto * (1 + margen)
    a = dict(ref_total=total_ref, proy=proy, meta_eq=meta_eq, meta_gn=meta_gn, habiles=habiles)

    areas = ref.groupby("AREA")["VALOR FACTURADO"].sum().rename("Facturado").to_frame()
    areas["Proyección"] = por_area
    areas["Participación"] = areas["Proyección"] / proy
    areas["Meta equilibrio"] = areas["Participación"] * meta_eq
    areas["Meta ganancia"] = areas["Participación"] * meta_gn
    areas["Brecha"] = areas["Meta equilibrio"] - areas["Proyección"]
    areas["Meta por día hábil"] = areas["Meta equilibrio"] / max(habiles, 1)
    areas = areas.fillna(0).sort_values("Meta equilibrio", ascending=False)

    cap_fact = float(ref.loc[ref["CAPITA"], "VALOR FACTURADO"].sum())
    cap = capita_real if capita_real > 0 else cap_fact
    evento = total_ref - cap_fact
    ev = ref[~ref["CAPITA"]].groupby("EPS")["VALOR FACTURADO"].sum().sort_values(ascending=False)
    ev = ev.rename("Facturado por evento").to_frame()
    ev["Participación"] = ev["Facturado por evento"] / (evento or 1)
    ev["Meta por evento"] = ev["Participación"] * (meta_eq - cap)
    ev["Brecha"] = ev["Meta por evento"] - ev["Facturado por evento"]

    cons = ref[ref["TIPO_CONSULTA"].notna()]
    metas = {
        "Área de servicio": areas,
        "Tipo de consulta": tabla_metas(cons, "TIPO_CONSULTA", unidades=True, **a),
        "Consultas más facturadas": tabla_metas(cons, "NOMBRE ARTICULO", top=15, unidades=True, **a),
        "Programas": tabla_metas(ref, "PROGRAMA", unidades=True, **a),
        "Médicos / profesionales": tabla_metas(ref, "NOMBRE PROFESIONAL", top=20, **a),
        "Especialidad": tabla_metas(ref, "ESPECIALIDAD", **a),
        "EPS": tabla_metas(ref, "EPS", **a),
        "Régimen": tabla_metas(ref, "REGIMEN", **a),
        "Tipo de servicio": tabla_metas(ref, "TIPO SERVICIO", top=15, unidades=True, **a),
        "Cápita vs. evento": ev.fillna(0),
    }
    for k, t in metas.items():
        t.index.name = k

    return dict(
        y_r=y_r, m_r=m_r, y_o=y_o, m_o=m_o, habiles=habiles, n_fest=n_fest, meses=meses,
        leidos=leidos, validos=len(df), total_ref=total_ref, proy=proy, gasto=gasto, margen=margen,
        meta_eq=meta_eq, meta_gn=meta_gn, prom=prom, diaria=diaria, metas=metas,
        prueba=dict(pred=pred, real=real, err=(pred / real - 1) if real else 0),
        esc=dict(
            cap=cap, cap_real=bool(capita_real > 0), evento=evento,
            pct=(cap_fact / total_ref) if total_ref else 0, meta_ev=meta_eq - cap,
            crec=((meta_eq - cap) / evento - 1) if evento else 0
        )
    )


# ==============================================================================
# TEXTOS EXPLICATIVOS
# ==============================================================================
def textos(r):
    m = r["metas"]
    brecha = r["meta_eq"] - r["proy"]
    fest = "ningún festivo" if r["n_fest"] == 0 else "1 festivo" if r["n_fest"] == 1 else f"{r['n_fest']} festivos"
    top3 = ", ".join(f"{i.lower()} ({mill(v)})" for i, v in m["Área de servicio"]["Brecha"].head(3).items())
    tc = m["Tipo de consulta"]
    partes = [
        f"{num(tc.loc[k, 'Unidades meta'])} consultas de {k.lower()} (unas {num(tc.loc[k, 'Por día hábil'])} por día hábil)"
        for k in ["Primera vez", "Control / programa", "Urgencias"] if k in tc.index
    ]
    pg = m["Programas"]
    e = r["esc"]
    gasto_seg = r["gasto"] if r["gasto"] else 1
    proy_seg = r["proy"] if r["proy"] else 1
    return {
        "Resumen": (
            f"En {mes_txt(r['y_r'], r['m_r'])} se facturaron {mill(r['total_ref'])}, el {pct(r['total_ref'] / gasto_seg)} "
            f"del gasto mensual de {pesos(r['gasto'])}. Para {mes_txt(r['y_o'], r['m_o'])} ({r['habiles']} días hábiles y "
            f"{fest}) se proyectan {mill(r['proy'])} si la operación sigue igual. "
            + (f"Para cubrir el gasto hay que facturar {mill(brecha)} más, un {pct(r['meta_eq'] / proy_seg - 1)} por "
               f"encima de la proyección." if brecha > 0 else f"La proyección supera el gasto en {mill(-brecha)}.")
            + f" Con una ganancia del {num(r['margen'] * 100)} % la meta sube a {mill(r['meta_gn'])}."
        ),
        "Área de servicio": (
            f"Cada área tiene una meta proporcional a lo que se proyecta que facture. Las mayores brechas "
            f"están en {top3}. La «Meta por día hábil» es lo que el área debería facturar en promedio "
            f"cada día hábil del mes."
        ),
        "Tipo de consulta": (
            f"Para llegar al equilibrio se necesitan cerca de {'; '.join(partes)}. Las unidades meta "
            f"salen de dividir la meta en pesos entre el valor promedio de cada consulta."
            if partes else "El archivo no tiene consultas registradas."
        ),
        "Consultas más facturadas": "Las 15 consultas que más facturan y cuántas se necesitarían en el mes para cumplir la meta.",
        "Programas": (
            f"Los programas agrupan las actividades de promoción y prevención y el control de enfermedades "
            f"crónicas. El de mayor peso es {pg.index[0].lower()}, con una meta de {mill(pg.iloc[0]['Meta equilibrio'])} "
            f"(unas {num(pg.iloc[0]['Unidades meta'])} atenciones en el mes)."
            if len(pg) else "No se identificaron programas en el archivo."
        ),
        "Médicos / profesionales": (
            "La meta de cada profesional mantiene su peso actual en la facturación. Es una "
            "referencia de productividad: ajústela según la agenda, el contrato y el tipo de "
            "servicio que presta."
        ),
        "Especialidad": "Metas agrupadas por especialidad o profesión.",
        "EPS": (
            "Cuánto debería facturarse a cada pagador. En los contratos por cápita facturar más no aumenta el "
            "ingreso; por eso la sección de cápita y evento es clave."
        ),
        "Régimen": "Metas por régimen de afiliación.",
        "Tipo de servicio": "Metas por tipo de servicio, con el número de servicios necesarios según su valor promedio.",
        "Cápita vs. evento": (
            f"El {pct(e['pct'], 0)} de lo facturado es cápita ({mill(e['cap'])}): un ingreso fijo que no crece aunque se "
            f"atienda más. Si se mantiene, la facturación por evento debe pasar de {mill(e['evento'])} a "
            f"{mill(e['meta_ev'])} ({'+' if e['crec'] >= 0 else ''}{pct(e['crec'], 0)}) para cubrir el gasto. "
            + ("Se usó el valor real del contrato de cápita." if e["cap_real"] else
               "Supuesto: lo facturado en cápita equivale al pago del contrato; escriba el valor real si lo conoce.")
        ),
        "Cómo se calculó": (
            f"La proyección usa el promedio diario que factura cada área según el tipo de día (lunes a viernes, sábado, "
            f"domingo y festivo), calculado con {len(r['meses'])} mes(es) de datos, y lo aplica al calendario del mes "
            f"proyectado con los festivos de Colombia. Prueba de precisión: con los días anteriores se predijo la última "
            f"semana cargada y el error fue de {pct(r['prueba']['err'])} ({mill(r['prueba']['pred'])} predichos frente a "
            f"{mill(r['prueba']['real'])} reales). Se leyeron {num(r['leidos'])} registros y se usaron {num(r['validos'])} "
            f"(documentos cerrados con valor positivo). Con más meses cargados la proyección mejora."
        ),
    }


# ==============================================================================
# FORMATO DE TABLAS
# ==============================================================================
def fmt_valor(col, v):
    if col == "Participación":
        return pct(v)
    if col in ("Cantidad", "Unidades meta", "Por día hábil"):
        return num(v)
    return mill(v)


def tabla_texto(t):
    d = t.copy()
    for c in d.columns:
        d[c] = [fmt_valor(c, v) for v in d[c]]
    return d


# ==============================================================================
# EXCEL
# ==============================================================================
def hacer_excel(r):
    from openpyxl.styles import Alignment, Font, PatternFill

    t = textos(r)
    buf = io.BytesIO()
    resumen = pd.DataFrame({
        "Concepto": [
            "Mes de referencia", "Mes proyectado", "Días hábiles", "Facturado mes de referencia",
            "Proyección", "Gasto mensual (meta de equilibrio)", "Meta con ganancia",
            "Brecha para el equilibrio", "Cápita", "Evento necesario"
        ],
        "Valor": [
            mes_txt(r["y_r"], r["m_r"]), mes_txt(r["y_o"], r["m_o"]), r["habiles"],
            round(r["total_ref"]), round(r["proy"]), round(r["meta_eq"]), round(r["meta_gn"]),
            round(r["meta_eq"] - r["proy"]), round(r["esc"]["cap"]), round(r["esc"]["meta_ev"])
        ]
    })
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        resumen.to_excel(w, sheet_name="Resumen", index=False)
        pd.DataFrame({"Tema": list(t), "Explicación": list(t.values())}).to_excel(w, sheet_name="Explicación", index=False)
        hojas = dict(r["metas"])
        hojas["Promedio por tipo de día"] = r["prom"].rename(columns=TIPOS_DIA).rename_axis("Área")
        for nombre, d in hojas.items():
            d.reset_index().to_excel(w, sheet_name=nombre.replace("/", "-")[:31], index=False)
        for ws in w.book.worksheets:
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="111111")
                c.alignment = Alignment(wrap_text=True)
            for j, col in enumerate(ws.iter_cols(min_row=1, max_row=1), start=1):
                titulo = str(col[0].value)
                letra = col[0].column_letter
                ws.column_dimensions[letra].width = 110 if titulo == "Explicación" else 40 if j == 1 else 18
                for celda in ws[letra][1:]:
                    if titulo == "Explicación":
                        celda.alignment = Alignment(wrap_text=True, vertical="top")
                    elif titulo == "Participación":
                        celda.number_format = "0.0%"
                    elif titulo in ("Cantidad", "Unidades meta", "Por día hábil"):
                        celda.number_format = "#,##0"
                    elif isinstance(celda.value, (int, float)) and titulo != "Valor":
                        celda.number_format = '"$"#,##0'
                    elif titulo == "Valor" and isinstance(celda.value, (int, float)) and celda.row != 4:
                        celda.number_format = '"$"#,##0'
    return buf.getvalue()


# ==============================================================================
# PDF
# ==============================================================================
def hacer_pdf(r, logo1=None, logo2=None):
    from reportlab.graphics.shapes import Drawing, Rect, String
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.lib.utils import ImageReader
    from reportlab.platypus import KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    ROJO = colors.HexColor("#E4002B")
    AZUL = colors.HexColor("#1F5FBF")
    TINTA = colors.HexColor("#111111")
    GRIS = colors.HexColor("#5C5C5C")

    s = getSampleStyleSheet()
    st_t = ParagraphStyle("t", parent=s["Title"], fontSize=19, leading=23, textColor=TINTA, alignment=0)
    st_s = ParagraphStyle("s", parent=s["Normal"], fontSize=10.5, textColor=GRIS)
    st_h = ParagraphStyle("h", parent=s["Heading2"], fontSize=13, textColor=ROJO, spaceBefore=10, spaceAfter=4)
    st_p = ParagraphStyle("p", parent=s["Normal"], fontSize=9.5, leading=13)
    st_c = ParagraphStyle("c", parent=s["Normal"], fontSize=7.5, leading=9)
    st_cr = ParagraphStyle("cr", parent=st_c, alignment=2)
    st_ch = ParagraphStyle("ch", parent=st_c, textColor=colors.white, alignment=1)

    t = textos(r)
    logos = [ImageReader(io.BytesIO(l)) if l else None for l in (logo1, logo2)]

    def encabezado(c, doc):
        ancho, alto = A4
        c.saveState()
        for i, img in enumerate(logos):
            if img is None:
                continue
            iw, ih = img.getSize()
            h = 1.3 * cm
            w = min(h * iw / ih, 4 * cm)
            h = w * ih / iw
            c.drawImage(
                img,
                1.4 * cm if i == 0 else ancho - 1.4 * cm - w,
                alto - 0.8 * cm - h - (1.3 * cm - h) / 2,
                w, h, mask="auto"
            )
        c.setFont("Helvetica", 8)
        c.setFillColor(GRIS)
        c.drawCentredString(ancho / 2, alto - 1.3 * cm, "E.S.E. Hospital Local de Yotoco")
        c.drawCentredString(ancho / 2, alto - 1.7 * cm, f"Proyección de facturación - {mes_txt(r['y_o'], r['m_o'])}")
        c.setStrokeColor(colors.HexColor("#CCCCCC"))
        c.line(1.4 * cm, alto - 2.3 * cm, ancho - 1.4 * cm, alto - 2.3 * cm)
        c.drawString(1.4 * cm, 1 * cm, f"Generado el {datetime.now():%d/%m/%Y}")
        c.drawRightString(ancho - 1.4 * cm, 1 * cm, f"Página {doc.page}")
        c.restoreState()

    def tabla(df, primera):
        cols = list(df.columns)
        filas = [[Paragraph(f"<b>{primera}</b>", st_ch)] + [Paragraph(f"<b>{c}</b>", st_ch) for c in cols]]
        for idx, row in df.iterrows():
            filas.append(
                [Paragraph(str(idx)[:70], st_c)] +
                [Paragraph(fmt_valor(c, row[c]), st_cr) for c in cols]
            )
        primero = 5.4 if len(cols) <= 6 else 3.8
        ancho_n = (18.2 - primero) / max(len(cols), 1)
        tb = Table(filas, colWidths=[primero * cm] + [ancho_n * cm] * len(cols), repeatRows=1)
        tb.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), TINTA),
            ("FONTSIZE", (0, 0), (-1, -1), 7.5),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LINEBELOW", (0, 1), (-1, -1), 0.25, colors.HexColor("#DDDDDD")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F4F4F4")]),
        ]))
        return tb

    def barras(df):
        d = df.drop(index="OTROS", errors="ignore").head(10)
        if d.empty:
            return Spacer(1, 2)
        mx = max(float(d["Meta equilibrio"].max()), float(d["Proyección"].max())) or 1.0
        alto = len(d) * 16 + 18
        g = Drawing(18.2 * cm, alto)
        x0, bw = 5.4 * cm, 18.2 * cm - 5.4 * cm - 2.2 * cm
        for i, (nombre, fila) in enumerate(d.iterrows()):
            y = alto - 16 * (i + 1)
            g.add(String(0, y + 3, str(nombre)[:38], fontName="Helvetica", fontSize=7, fillColor=TINTA))
            g.add(Rect(x0, y, bw * float(fila["Meta equilibrio"]) / mx, 11, strokeColor=ROJO, strokeWidth=1.2, fillColor=None))
            g.add(Rect(x0, y + 3, bw * float(fila["Proyección"]) / mx, 5, strokeColor=None, fillColor=AZUL))
            g.add(String(18.2 * cm, y + 3, mill(fila["Meta equilibrio"]), fontName="Helvetica", fontSize=7, textAnchor="end"))
        g.add(String(0, 2, "Azul: proyección · Rojo: meta de equilibrio", fontName="Helvetica", fontSize=7, fillColor=GRIS))
        return g

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4, topMargin=2.8 * cm, bottomMargin=1.6 * cm,
        leftMargin=1.4 * cm, rightMargin=1.4 * cm,
        title=f"Proyección de facturación {mes_txt(r['y_o'], r['m_o'])}"
    )
    E = [
        Paragraph("Informe de proyección de facturación", st_t),
        Paragraph(f"{mes_txt(r['y_o'], r['m_o']).capitalize()} · datos de referencia: {mes_txt(r['y_r'], r['m_r'])}", st_s),
        Spacer(1, 10),
    ]
    brecha = r["meta_eq"] - r["proy"]
    kpi = Table(
        [[
            f"Facturado {MESES[r['m_r']]}", f"Proyección {MESES[r['m_o']]}", "Meta de equilibrio",
            "Falta para el equilibrio" if brecha > 0 else "Supera el equilibrio"
        ], [
            mill(r["total_ref"]), mill(r["proy"]), mill(r["meta_eq"]), mill(abs(brecha))
        ]],
        colWidths=[4.55 * cm] * 4
    )
    kpi.setStyle(TableStyle([
        ("LINEABOVE", (0, 0), (-1, 0), 2, TINTA),
        ("FONTSIZE", (0, 0), (-1, 0), 8),
        ("TEXTCOLOR", (0, 0), (-1, 0), GRIS),
        ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 1), (-1, 1), 15),
        ("TEXTCOLOR", (3, 1), (3, 1), ROJO if brecha > 0 else TINTA),
        ("TOPPADDING", (0, 1), (-1, 1), 6),
        ("BOTTOMPADDING", (0, 1), (-1, 1), 8),
    ]))
    E += [kpi, Paragraph("Resumen", st_h), Paragraph(t["Resumen"], st_p)]

    con_barras = {"Área de servicio", "Programas", "Médicos / profesionales", "EPS"}
    for nombre, df in r["metas"].items():
        E.append(Paragraph(nombre if nombre != "Cápita vs. evento" else "Cápita frente a evento", st_h))
        E.append(Paragraph(t[nombre], st_p))
        E.append(Spacer(1, 4))
        if nombre in con_barras and "Proyección" in df.columns:
            E.append(barras(df))
        if not df.empty:
            E.append(tabla(df, "Concepto"))
        E.append(Spacer(1, 4))

    E += [
        KeepTogether([Paragraph("Cómo se calculó", st_h), Paragraph(t["Cómo se calculó"], st_p), Spacer(1, 4)]),
        tabla(r["prom"].rename(columns=TIPOS_DIA).rename_axis("Área"), "Área"),
        Spacer(1, 6),
        Paragraph(
            "Cómo leer las tablas: <b>Proyección</b> es lo que se facturaría si todo sigue igual; <b>Meta "
            "equilibrio</b> es lo que se debe facturar para cubrir el gasto; <b>Brecha</b> es la diferencia; "
            "<b>Unidades meta</b> es el número de servicios necesarios según su valor promedio.",
            st_c
        ),
    ]
    doc.build(E, onFirstPage=encabezado, onLaterPages=encabezado)
    return buf.getvalue()


# ==============================================================================
# INTERFAZ
# ==============================================================================
def leer_logo(subido, nombre):
    if subido is not None:
        return subido.getvalue()
    for ext in (".png", ".jpg", ".jpeg"):
        p = RAIZ / f"{nombre}{ext}"
        if p.exists():
            return p.read_bytes()
    return None


@st.cache_data(show_spinner=False)
def calcular(archivos, gasto, margen, capita, mes_obj):
    df = pd.concat([leer_excel(b) for _, b in archivos], ignore_index=True)
    df, leidos = preparar(df)
    return analizar(df, leidos, gasto, margen, capita, mes_obj)


with st.sidebar:
    st.header("Parámetros")
    gasto = st.number_input("Gasto mensual del hospital ($)", min_value=0, value=581_014_027, step=1_000_000)
    margen = st.number_input("Ganancia deseada (%)", min_value=0, max_value=50, value=10) / 100
    capita = st.number_input(
        "Valor real mensual de la cápita ($, opcional)",
        min_value=0, value=0, step=1_000_000,
        help="Si lo deja en 0 se usa lo facturado en contratos capitados."
    )
    elegir = st.checkbox("Elegir el mes a proyectar")
    mes_obj = None
    if elegir:
        c1, c2 = st.columns(2)
        anio = c1.number_input("Año", 2024, 2040, date.today().year)
        mes = c2.selectbox("Mes", list(range(1, 13)), format_func=lambda m: MESES[m].capitalize())
        mes_obj = (int(anio), int(mes))
    st.divider()
    st.caption("Los logos se toman de logo1.png y logo2.png del repositorio. Puede cambiarlos aquí:")
    l1 = st.file_uploader("Logo 1 (izquierda)", type=["png", "jpg", "jpeg"])
    l2 = st.file_uploader("Logo 2 (derecha)", type=["png", "jpg", "jpeg"])

logo1, logo2 = leer_logo(l1, "logo1"), leer_logo(l2, "logo2")
c1, c2, c3 = st.columns([1, 4, 1])
if logo1:
    c1.image(logo1, width=140)
if logo2:
    c3.image(logo2, width=140)
c2.markdown(
    "<h1 style='text-align:center;margin-bottom:0'>Proyección de facturación del próximo mes</h1>"
    "<p style='text-align:center;color:#5c5c5c'>E.S.E. Hospital Local de Yotoco · metas por área, consulta, "
    "programa, médico y EPS</p>",
    unsafe_allow_html=True
)

archivos = st.file_uploader(
    "Suba el consolidado de facturación (.xlsx, hoja «Plantilla De Informe»). "
    "Puede subir varios meses a la vez.",
    type=["xlsx", "xls"],
    accept_multiple_files=True
)
if not archivos:
    st.info("Suba el Excel del consolidado del mes para comenzar.")
    st.stop()

if st.button("Generar proyección", type="primary") or st.session_state.get("listo"):
    st.session_state["listo"] = True
else:
    st.stop()

try:
    with st.spinner("Calculando proyección y metas…"):
        r = calcular(
            tuple((a.name, a.getvalue()) for a in archivos),
            float(gasto), float(margen), float(capita), mes_obj
        )
except Exception as e:
    st.error(f"No se pudo procesar el archivo: {e}")
    st.stop()

t = textos(r)
brecha = r["meta_eq"] - r["proy"]
k1, k2, k3, k4 = st.columns(4)
k1.metric(f"Facturado {MESES[r['m_r']]}", mill(r["total_ref"]))
k2.metric(f"Proyección {MESES[r['m_o']]}", mill(r["proy"]))
k3.metric("Meta de equilibrio", mill(r["meta_eq"]))
k4.metric("Falta para el equilibrio" if brecha > 0 else "Supera el equilibrio", mill(abs(brecha)))
st.write(t["Resumen"])

nombre = f"proyeccion_facturacion_{r['y_o']}_{r['m_o']:02d}"
d1, d2 = st.columns(2)
try:
    d1.download_button(
        "Descargar informe PDF", hacer_pdf(r, logo1, logo2),
        f"{nombre}.pdf", "application/pdf", type="primary"
    )
except Exception as e:
    d1.error(f"No se pudo generar el PDF: {e}")
d2.download_button(
    "Descargar metas en Excel", hacer_excel(r),
    f"{nombre}.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

st.subheader("Facturación diaria proyectada")
st.bar_chart(r["diaria"].rename("Proyección ($)"))

pestañas = st.tabs(list(r["metas"]) + ["Cómo se calculó"])
for tab, (nombre_t, df) in zip(pestañas, r["metas"].items()):
    with tab:
        st.write(t[nombre_t])
        if "Proyección" in df.columns and not df.empty:
            graf = df.drop(index="OTROS", errors="ignore").head(10)[["Proyección", "Meta equilibrio"]]
            if not graf.empty:
                st.bar_chart(graf, horizontal=True, stack=False)
        st.dataframe(tabla_texto(df), use_container_width=True)

with pestañas[-1]:
    st.write(t["Cómo se calculó"])
    st.markdown("**Facturación promedio por día, según área y tipo de día**")
    st.dataframe(tabla_texto(r["prom"].rename(columns=TIPOS_DIA)), use_container_width=True)

st.caption(
    "Laura Juliana Loaiza Saavedra · UNIMINUTO. Las proyecciones son un apoyo para la decisión "
    "administrativa y asistencial, no la reemplazan."
)
